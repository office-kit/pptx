// The editor controller — the façade the UI talks to.
//
// It owns the document, runs commands through the registry, and holds the
// transient UI state that several components share (which command dialog is
// open, the toast queue). Toolbars, panels,
// context menus and shortcuts all funnel through `invoke` / `openDialog`,
// so there is exactly one path from "user intent" to "library call".

import type { GalleryShape } from './shape-gallery.ts';
import { lockedShapeIds, selectionLocked } from './shape-locks.ts';
import {
  setShapeLocked,
  setShapeZIndex,
  groupShapes,
  getDrawingGuides,
  getDrawingGuidesVisible,
  setDrawingGuides,
  type DrawingGuide,
  getTableCells,
  getTableCellText,
  setTableCellText,
  copyShape,
  importSlide,
  moveSlide,
  addBlankSlide,
  addSlide,
  addSlideImage,
  addSlideTextBox,
  getShapeText,
  getShapeKind,
  getShapeRotation,
  setShapeImage,
  emu,
  loadPresentation,
  getSlides,
  getSlideShapes,
  getSlideSize,
  findShapeById,
  type PresentationData,
  getShapeBoundsResolved,
  getShapeId,
  inches,
  removeShape,
  setShapeBounds,
  type SlideShapeData,
  type ShapeBounds,
  type TextFormat,
  type ParagraphProperties,
  setParagraphAlignment,
  getSlideLayout,
  getSlideLayoutPartName,
  getSlideMasterPartName,
  getSlideMasterPartNames,
} from '@office-kit/pptx';
import type { ViewMode } from './view-modes.ts';
import type { TextFormatToggle } from './text-format-toggle.ts';
import {
  copyTableCellValues,
  serializeTableClipboard,
  canPasteTableCells,
  pasteTableCells,
} from './table-clipboard.ts';
import { neighboringTableCell, tableCellsInRange, tableSelectionBlock } from './table-selection.ts';
import {
  applyShapeFormat,
  copiedFormatLimits,
  readShapeFormat,
  type CopiedFormat,
} from './format-clipboard.ts';
import { textFormatsInRange } from './text-format-selection.ts';
import { inheritHeaderFooter } from './header-footer.ts';
import { fitReplacedImage } from './image-fit.ts';
import { newSlideLayout } from './new-slide.ts';
import { getCommand, type Command, type CommandContext } from './registry.ts';
import { capabilityById } from '../manifest/index.ts';
import { EditorDocument } from './document.svelte.ts';
import { t } from '../i18n/i18n.svelte.ts';
import { ViewPreferences } from './view-preferences.svelte.ts';
import { shapeScope, invert, project, type Matrix } from '../canvas/group-space.ts';
import { projectedBounds } from '../canvas/transformed-snapping.ts';
import type { Rect } from '../canvas/snapping.ts';
import { selectedSlideIndices, selectedShapeId, selectedShapeIds } from './selection.ts';
import {
  buildClipboardDeck,
  clipboardShapes,
  pasteSource,
  selectedSlidesFileName,
  type ClipboardContent,
  type ClipboardDeck,
  type ClipboardKind,
} from './clipboard-deck.ts';
import {
  canReadSystemClipboard,
  pastedPicture,
  readSystemClipboard,
  systemClipboardFromEvent,
  writeSystemClipboard,
  type SystemClipboard,
} from './system-clipboard.ts';
import { parseHtmlTextClipboard } from './html-text-clipboard.ts';
import { replayTextEdits } from './text-edit-preview.ts';
import { downloadPptxBytes } from './download.ts';
import type { PendingProposal } from './proposal.ts';

export interface Toast {
  readonly id: number;
  readonly kind: 'info' | 'error';
  readonly message: string;
}

/**
 * Commands the inline text editor hands to the context menu. They act on the
 * text range selected when the menu opened; the menu never takes focus from
 * the editor, so the caret and selection stay where they are.
 */
export interface TextContextMenu {
  /** True for text being edited in a table cell. */
  readonly cell: boolean;
  /** True when a non-empty range is selected (Cut, Copy and Hyperlink need one). */
  readonly hasSelection: boolean;
  readonly cut: () => void;
  readonly copy: () => void;
  readonly paste: () => void;
  /** Ends editing, keeping the edited shape (or cell) selected. */
  readonly exit: () => void;
  readonly hyperlink: () => void;
  /** The editor element, so dialogs opened from the menu can return focus to it. */
  readonly element: HTMLElement | undefined;
}

export interface ContextMenuState {
  readonly source?: 'outline';
  readonly text?: TextContextMenu;
  readonly outlineText?: {
    readonly moveUp: () => void;
    readonly moveDown: () => void;
    readonly canMoveUp: boolean;
    readonly canMoveDown: boolean;
    promote: () => void;
    demote: () => void;
    copy: () => void;
    cut: () => void;
    paste: () => void;
    hasTextSelection: boolean;
    canPromote: boolean;
    canDemote: boolean;
    hyperlink: () => void;
  };
  readonly x: number;
  readonly y: number;
}

/**
 * This editor's last copy. The payload is built from a byte snapshot, so it is
 * independent of live edits and history.
 */
interface OwnClipboard {
  readonly id: string;
  readonly kind: ClipboardKind;
  readonly deck: Promise<ClipboardDeck>;
  /** Whether the copy reached the system clipboard. */
  written: 'pending' | 'done' | 'failed';
}

/** A paste's source: this editor's payload, or one read back from another editor's. */
type PasteDeck = { readonly kind: ClipboardKind; readonly pres: Promise<PresentationData> };

const EMU_PER_PX = 9525;
const DEFAULT_SLIDE = { width: 12192000, height: 6858000 };
const CLIPBOARD_ID_BYTES = 16;

const PASTE_OFFSET = inches(0.25);
const PASTED_TEXT_BOX = { x: inches(2), y: inches(1.5), w: inches(4), h: inches(1), text: 'Text' };

let toastSeq = 0;

// The page's most recently used editor takes keys typed while nothing is
// focused, as a lone editor always has. Keys typed in the host page's own
// controls, or in another editor, never reach it.
let activeShell: HTMLElement | undefined;

export interface EditorControllerOptions {
  /**
   * The editor runs in a frame of the development preview, which presents slide
   * shows and hosts the Agents pane through `postMessage`.
   */
  hostFrame?: boolean;
  /** Where Help ▸ Feedback leads; without it the menu has no Feedback item. */
  feedbackUrl?: string;
}

/** What can be open over the slide. Those that act on the selection carry the id of their command. */
export type DialogId =
  | 'addSlideChart'
  | 'addSlideComment'
  | 'altText'
  | 'compressPictures'
  | 'font'
  | 'gridOptions'
  | 'headerFooter'
  | 'paragraph'
  | 'properties'
  | 'reorderObjects'
  | 'replaceTextInPresentation'
  | 'setChartSpec'
  | 'setShapeHyperlink'
  | 'setShapeImage'
  | 'setShapeImageCrop'
  | 'setSlideSize'
  | 'setSlideTransition'
  | 'setTableCellClickAction'
  | 'showProperties'
  | 'zoom';

export class EditorController {
  readonly hostFrame: boolean;
  readonly feedbackUrl: string | undefined;
  /** The editor's root element. Queries and key handling stay inside it. */
  #shell: HTMLElement | undefined;

  constructor(options: EditorControllerOptions = {}) {
    this.hostFrame = options.hostFrame ?? false;
    this.feedbackUrl = options.feedbackUrl;
  }

  get shell(): HTMLElement | undefined {
    return this.#shell;
  }

  /** Called by EditorApp with its root element on mount, and with undefined on unmount. */
  attachShell(shell: HTMLElement | undefined): void {
    if (!shell && activeShell === this.#shell) activeShell = undefined;
    this.#shell = shell;
    if (shell) activeShell ??= shell;
  }

  /** Marks this editor as the one that takes keys typed while nothing is focused. */
  activate(): void {
    activeShell = this.#shell;
  }

  /** Whether a window-level key or clipboard event belongs to this editor. */
  ownsEvent(event: Event): boolean {
    const shell = this.#shell;
    if (!shell) return false;
    const path = event.composedPath();
    if (path.includes(shell)) return true;
    const target = path[0];
    const unfocused =
      !(target instanceof Element) ||
      target === target.ownerDocument.body ||
      target === target.ownerDocument.documentElement;
    return unfocused && activeShell === shell;
  }

  readonly doc = new EditorDocument();
  readonly view = new ViewPreferences();
  inlineTextFormat = $state<{
    formats: TextFormat[];
    displayFormats?: TextFormat[];
    paragraphs: ParagraphProperties[];
    editParagraphs: (
      edit: (shape: Parameters<typeof setParagraphAlignment>[0], index: number) => void,
    ) => void;
    alignment: string;
    align: (alignment: string) => void;
    apply: (format: TextFormat, reset?: boolean) => void;
    toggle: (property: TextFormatToggle) => void;
    // The menu bar's commands for text being edited on the slide; they act on
    // the selected range and leave the caret in the text.
    hasSelection?: boolean;
    clipboard?: (action: 'copy' | 'cut' | 'paste') => void;
    pastePlain?: () => void;
    hyperlink?: () => void;
    pickUpStyle?: () => void;
    applyStyle?: () => void;
    /** The text editor, so dialogs return focus to it. */
    element?: () => HTMLElement | undefined;
  } | null>(null);
  /** Selection-aware formatting target used by the speaker-notes editor. */
  notesInlineTextFormat = $state<{
    formats: TextFormat[];
    /** Optional theme-resolved view of `formats` for toolbar controls. */
    displayFormats?: TextFormat[];
    apply: (format: TextFormat, reset?: boolean) => void;
    toggle: (property: TextFormatToggle) => void;
    /** The notes editor, so dialogs return focus to it. */
    element: () => HTMLElement | undefined;
  } | null>(null);
  /** Whether the host's Agents pane is open; null in an editor without one. */
  agentsOpen = $state<boolean | null>(null);
  /** Bumped when the host returns focus to the Agents button. */
  agentsFocusRequest = $state(0);
  thumbnailsVisible = $state(true);
  selectionPaneVisible = $state(false);
  propertiesPaneVisible = $state(false);
  propertiesPaneMode = $state<'selection' | 'background'>('selection');
  alignmentReference = $state<'selection' | 'slide'>('selection');
  formatPaneTab = $state<'paint' | 'effects' | 'size' | 'video'>('paint');
  /** The Format Shape pane's Shape Options / Text Options switch. */
  formatPaneOptions = $state<'shape' | 'text'>('shape');
  formatPaneTextTab = $state<'textFill' | 'textEffects' | 'textbox'>('textFill');
  /**
   * Expanded Format pane sections by id. Like the reference desktop app, every section
   * starts collapsed and keeps what the user opened for the session.
   */
  formatPaneSections = $state<Record<string, boolean>>({});
  thumbnailWidth = $state<number | null>(null);
  outlineWidth = $state<number | null>(null);
  // The reference desktop app's (Mac) outline shows formatting by default.
  outlineShowFormatting = $state(true);
  viewMode = $state<ViewMode>('normal');
  // The reference desktop app (Mac) opens Slide Sorter at 80%.
  sorterZoom = $state(0.8);
  /** View ▸ Reading View in an editor without a host viewer: the full-window reader. */
  readingView = $state(false);
  // Normal view shows the notes pane by default, as the reference desktop app does.
  notesVisible = $state(true);
  // One line tall, as the reference desktop app (Mac) opens it (see NotesPane).
  notesHeight = $state(44);
  notesFocusRequest = $state(0);
  /** Bumped by Edit Text; the canvas starts editing the selected shape's text. */
  textEditRequest = $state(0);
  /** `replace` selects the text, so typing replaces it. */
  textEditReplaces = false;
  editSelectedText(replace = false): void {
    this.textEditReplaces = replace;
    this.textEditRequest++;
  }

  /** Title bar AutoSave: the editor saves through the host while it is on. */
  autoSave = $state(true);
  /** A proposed version that collided with the user's edits, awaiting their choice. */
  proposal = $state.raw<PendingProposal | null>(null);
  /** The Accessibility issue list (status bar, Review ▸ Check Accessibility). */
  accessibilityOpen = $state(false);
  /** Where Insert ▸ Symbol's picker opens (the button's rectangle), or null when closed. */
  /** Where the Shapes gallery is open, under its button. */
  shapeGallery = $state<DOMRect | null>(null);
  /** The shape chosen in the gallery, drawn by dragging on the slide. */
  drawShape = $state<GalleryShape | null>(null);
  openShapeGallery(anchor: HTMLElement): void {
    this.shapeGallery = this.shapeGallery ? null : anchor.getBoundingClientRect();
  }
  /** The Insert ▸ Text Art button while its gallery is open. */
  textArtGallery = $state<HTMLElement | null>(null);
  openTextArtGallery(anchor: HTMLElement): void {
    this.textArtGallery = this.textArtGallery ? null : anchor;
  }

  showNotes(): void {
    if (this.viewMode !== 'normal' && this.viewMode !== 'outline') this.setViewMode('normal');
    this.notesVisible = true;
    this.notesFocusRequest++;
  }

  /** The format panel is beside the slide, the outline and the template, not the sorter. */
  #leaveSorter(): void {
    this.contextMenu = null;
    if (this.viewMode === 'sorter') this.setViewMode('normal');
  }

  showBackgroundFormat(): void {
    this.#leaveSorter();
    this.selectionPaneVisible = false;
    this.propertiesPaneVisible = true;
    this.propertiesPaneMode = 'background';
  }

  showShapeFormat(tab: 'paint' | 'effects' | 'size' | 'video' = 'paint'): void {
    this.#leaveSorter();
    this.selectionPaneVisible = false;
    this.propertiesPaneVisible = true;
    this.propertiesPaneMode = 'selection';
    this.formatPaneOptions = 'shape';
    this.formatPaneTab = tab;
    // Size and Position... lands on the Size and Position sections, open.
    if (tab === 'size')
      this.formatPaneSections = { ...this.formatPaneSections, size: true, position: true };
  }

  /** Opens the Format pane on Text Options (Format Text Effects... opens Text Effects). */
  showTextFormat(tab: 'textFill' | 'textEffects' | 'textbox'): void {
    this.showShapeFormat();
    this.formatPaneOptions = 'text';
    this.formatPaneTextTab = tab;
  }

  setViewMode(mode: ViewMode): void {
    this.contextMenu = null;
    if (mode === 'outline') this.thumbnailsVisible = true;
    // Slide Master view opens on the current slide's layout, as the reference desktop app does.
    if (mode === 'slideMaster' && this.viewMode !== 'slideMaster') {
      const slide = this.doc.currentSlide;
      const layout = slide ? getSlideLayout(slide) : null;
      const first = getSlideMasterPartNames(this.doc.pres)[0] ?? null;
      this.selectMasterCell(
        layout ? (getSlideMasterPartName(layout) ?? first) : first,
        layout ? getSlideLayoutPartName(layout) : null,
      );
    } else if (mode !== 'slideMaster' && this.doc.layoutTarget) {
      this.doc.select({ kind: 'none', slideIndex: this.doc.selection.slideIndex });
      this.doc.layoutTarget = null;
    }
    this.viewMode = mode;
  }

  /** Slide Master view: the master whose cell (or one of whose layouts) is selected. */
  get selectedMaster(): string | null {
    return this.doc.layoutTarget?.master ?? null;
  }
  /** Selects a master (`layout` null) or one of its layouts in Slide Master view. */
  selectMasterCell(master: string | null, layout: string | null): void {
    // Shape ids belong to the part that was open.
    this.doc.select({ kind: 'none', slideIndex: this.doc.selection.slideIndex });
    this.doc.layoutTarget = { master, partName: layout };
  }

  /** Slides and comments belong to the deck, so adding one returns from the template to it. */
  #leaveTemplate(): void {
    if (this.doc.layoutTarget) this.setViewMode('normal');
  }

  /** Reading View: the host's rendered viewer, or the editor's own reader without one. */
  openReadingView(): void {
    if (this.canPresent) this.present('reading');
    else {
      this.contextMenu = null;
      this.readingView = true;
    }
  }

  drawingGuides(): readonly DrawingGuide[] {
    this.doc.version;
    const size = getSlideSize(this.doc.pres);
    return (
      getDrawingGuides(this.doc.pres) ??
      (size
        ? [
            { id: 1, axis: 'x', position: size.width / 2, color: '#808080' },
            { id: 2, axis: 'y', position: size.height / 2, color: '#808080' },
          ]
        : [])
    );
  }

  guidesVisible(): boolean {
    this.doc.version;
    return this.view.drawing ?? getDrawingGuidesVisible(this.doc.pres) ?? false;
  }

  addDrawingGuide(axis: 'x' | 'y'): void {
    const size = getSlideSize(this.doc.pres);
    if (!size) return;
    const guides = this.drawingGuides();
    const id = Math.max(0, ...guides.map((item) => item.id)) + 1;
    const position =
      (axis === 'x' ? size.width : size.height) / 2 +
      91440 * guides.filter((item) => item.axis === axis).length;
    this.doc.transact(t('Edit guides'), () =>
      setDrawingGuides(this.doc.pres, [...guides, { id, axis, position, color: '#888888' }]),
    );
    this.view.save({ grid: this.view.grid, smart: this.view.smart, drawing: true });
  }

  /** Command whose argument dialog is currently open (null = none). */
  activeDialog = $state<DialogId | null>(null);
  /** Initial tab for the shared Font dialog. */
  fontDialogTab = $state<'font' | 'character'>('font');
  /** Where focus goes back when the Font or Paragraph dialog closes. */
  dialogReturnFocus: HTMLElement | null = null;
  linkTableCell = $state<{ row: number; col: number } | null>(null);
  linkTextRange = $state<{ start: number; end: number } | null>(null);
  /** The format painter's pickup, shared by the canvas and the panels. */
  formatClipboard = $state<CopiedFormat | null>(null);
  toasts = $state<Toast[]>([]);

  get ctx(): CommandContext {
    return { doc: this.doc };
  }

  command(id: string): Command | undefined {
    return getCommand(id);
  }

  canRun(id: string): boolean {
    this.doc.version;
    const cmd = getCommand(id);
    return cmd ? cmd.canRun(this.ctx) : false;
  }

  reorderMembers(): SlideShapeData[] {
    this.doc.version;
    const slide = this.doc.currentSlide;
    const ids = new Set(selectedShapeIds(this.doc.selection));
    if (!slide || ids.size < 2) return [];
    const siblings = shapeScope(slide, ids.values().next().value ?? null).shapes;
    const members = siblings.filter((shape) => ids.has(getShapeId(shape)));
    return members.length === ids.size ? members : [];
  }

  reorderSelection(frontToBack: readonly number[]): void {
    const members = this.reorderMembers();
    const selected = new Set(members.map(getShapeId));
    if (
      members.length !== frontToBack.length ||
      new Set(frontToBack).size !== selected.size ||
      frontToBack.some((id) => !selected.has(id))
    )
      return;
    const slide = this.doc.currentSlide!;
    const siblings = shapeScope(slide, frontToBack[0] ?? null).shapes;
    const byId = new Map(members.map((shape) => [getShapeId(shape), shape]));
    const backToFront = [...frontToBack].reverse();
    let index = 0;
    const ordered = siblings.map((shape) =>
      selected.has(getShapeId(shape)) ? byId.get(backToFront[index++]!)! : shape,
    );
    if (ordered.every((shape, i) => getShapeId(shape) === getShapeId(siblings[i]!))) return;
    this.doc.transact(t('Reorder Objects'), () => setShapeZIndex(ordered, 0));
  }

  private regroupMembers(): SlideShapeData[] {
    this.doc.version;
    const selection = this.doc.selection;
    const slide = this.doc.currentSlide;
    const members =
      slide && selection.kind === 'shape'
        ? this.doc.regroupHistory.members(slide, selection.shapeIds)
        : [];
    const locked = slide ? lockedShapeIds(slide) : new Set<number>();
    return members.some((shape) => locked.has(getShapeId(shape))) ? [] : members;
  }

  canRegroup(): boolean {
    if (this.selectionLocked()) return false;
    return this.regroupMembers().length >= 2;
  }

  regroupSelection(): void {
    const members = this.regroupMembers();
    if (members.length < 2 || this.selectionLocked()) return;
    this.doc.transact(t('Regroup'), () => {
      const group = groupShapes(members);
      this.doc.regroupHistory.forget(this.doc.currentSlide!, members);
      this.doc.selectShape(this.doc.selection.slideIndex, getShapeId(group));
    });
  }

  /** Execute a command immediately with fully-supplied args. */
  invoke(id: string, args: Record<string, unknown> = {}): unknown {
    const cmd = getCommand(id);
    if (!cmd) {
      this.toast('error', `Unknown command: ${id}`);
      return undefined;
    }
    if (!cmd.canRun(this.ctx)) {
      const cap = capabilityById.get(id);
      this.toast('error', `${cap?.label ?? id}: select a ${cap?.operand ?? 'target'} first.`);
      return undefined;
    }
    try {
      return cmd.run(this.ctx, args);
    } catch (err) {
      this.toast('error', `${id}: ${(err as Error).message}`);
      return undefined;
    }
  }

  openDialog(id: DialogId): void {
    if (id === 'addSlideComment') this.#leaveTemplate();
    this.activeDialog = id;
  }

  /** Place decoded image bytes as one undoable edit, or replace one selected picture. */
  applyImage(
    bytes: Uint8Array,
    name: string,
    width: number,
    height: number,
    replace = false,
  ): boolean {
    const slide = this.doc.currentSlide;
    if (!slide) return false;
    if (![width, height].every((value) => Number.isFinite(value) && value > 0)) {
      this.toast('error', t('The image could not be read'));
      return false;
    }
    const selection = this.doc.selection;
    try {
      if (replace) {
        const ids = selectedShapeIds(selection);
        const shape = ids.length === 1 ? findShapeById(slide, ids[0]!) : null;
        if (!shape || getShapeKind(shape) !== 'picture') return false;
        this.doc.transact(t('Replace image'), () => {
          setShapeImage(shape, bytes);
          fitReplacedImage(this.doc.pres, shape, { width, height });
        });
      } else {
        const size = getSlideSize(this.doc.pres);
        if (!size) return false;
        const scale = Math.min((size.width * 0.8) / width, (size.height * 0.8) / height);
        const w = emu(Math.max(1, Math.round(width * scale)));
        const h = emu(Math.max(1, Math.round(height * scale)));
        this.doc.transact(t('Insert image'), () => {
          const shape = addSlideImage(slide, bytes, {
            name,
            x: emu(Math.round((size.width - w) / 2)),
            y: emu(Math.round((size.height - h) / 2)),
            w,
            h,
          });
          this.doc.selectShape(getSlides(this.doc.pres).indexOf(slide), getShapeId(shape));
        });
      }
      return true;
    } catch (error) {
      this.toast(
        'error',
        `${t('The image could not be inserted')}: ${error instanceof Error ? error.message : String(error)}`,
      );
      return false;
    }
  }

  closeDialog(): void {
    const returnFocus =
      this.activeDialog === 'font' || this.activeDialog === 'paragraph'
        ? this.dialogReturnFocus
        : null;
    this.dialogReturnFocus = null;
    this.activeDialog = null;
    this.linkTextRange = null;
    this.linkTableCell = null;
    if (returnFocus?.isConnected) queueMicrotask(() => returnFocus.focus());
  }

  openFontDialog(tab: 'font' | 'character' = 'font', returnFocus?: HTMLElement): void {
    this.fontDialogTab = tab;
    this.dialogReturnFocus = returnFocus ?? null;
    this.activeDialog = 'font';
  }

  /** Opens the Paragraph dialog for the paragraphs the selection toolbar would format. */
  openParagraphDialog(returnFocus?: HTMLElement): void {
    this.dialogReturnFocus = returnFocus ?? null;
    this.activeDialog = 'paragraph';
  }

  toast(kind: Toast['kind'], message: string): void {
    const id = ++toastSeq;
    this.toasts = [...this.toasts, { id, kind, message }];
    setTimeout(
      () => {
        this.toasts = this.toasts.filter((t) => t.id !== id);
      },
      kind === 'error' ? 6000 : 3000,
    );
  }

  // --- Zoom --------------------------------------------------------------
  /** Canvas zoom as a fraction of the reference desktop app's (Mac) 100% (one slide point per screen point). */
  zoom = $state(1);
  autoFitZoom = $state(true);
  /** When set by the canvas, `fit` recomputes to this multiplier. */
  fitZoom = $state(1);

  get minZoomPercent(): number {
    return this.viewMode === 'sorter' ? 20 : 10;
  }
  get maxZoomPercent(): number {
    return this.viewMode === 'sorter' ? 200 : 400;
  }
  /** The zoom the status bar shows: each kind of view keeps its own. */
  get viewZoom(): number {
    if (this.viewMode === 'sorter') return this.sorterZoom;
    return this.zoom;
  }
  /** Whether Fit applies to the current view (Slide Sorter has no fit). */
  get viewAutoFitZoom(): boolean {
    if (this.viewMode === 'sorter') return false;
    return this.autoFitZoom;
  }

  setZoom(z: number): void {
    const clamped = Math.max(this.minZoomPercent / 100, Math.min(z, this.maxZoomPercent / 100));
    if (this.viewMode === 'sorter') this.sorterZoom = clamped;
    else {
      this.autoFitZoom = false;
      this.zoom = clamped;
    }
  }
  zoomIn(): void {
    const percent = Math.round(this.viewZoom * 100);
    this.setZoom((Math.floor(percent / 10) + 1) / 10);
  }
  zoomOut(): void {
    const percent = Math.round(this.viewZoom * 100);
    this.setZoom((Math.ceil(percent / 10) - 1) / 10);
  }
  zoomFit(): void {
    if (this.viewMode === 'sorter') this.sorterZoom = 0.8;
    else {
      this.autoFitZoom = true;
      this.zoom = this.fitZoom;
    }
  }

  // --- Context menu ------------------------------------------------------
  contextMenu = $state<ContextMenuState | null>(null);
  openContextMenu(
    x: number,
    y: number,
    options: Pick<ContextMenuState, 'source' | 'outlineText' | 'text'> = {},
  ): void {
    this.contextMenu = { x, y, ...options };
  }
  closeContextMenu(): void {
    this.contextMenu = null;
  }

  // --- Clipboard & shape actions -----------------------------------------
  #clipboard = $state.raw<OwnClipboard | { values: string[][] } | null>(null);

  /** Resolve the currently selected shapes to live objects. */
  selectedShapes(): SlideShapeData[] {
    const sel = this.doc.selection;
    const ids = selectedShapeIds(sel);
    const slide = this.doc.slideAt(sel.slideIndex);
    if (!slide || !ids.length) return [];
    const shapes = new Map(getSlideShapes(slide).map((shape) => [getShapeId(shape), shape]));
    return ids.map((id) => shapes.get(id)).filter((s): s is SlideShapeData => s != null);
  }

  moveCellSelection(dr: number, dc: number, extend = false): void {
    const selection = this.doc.selection;
    if (selection.kind !== 'cell') return;
    const table = this.doc.shapeById(selection.slideIndex, selection.shapeId);
    if (!table) return;
    const current = selection.end ?? selection;
    const next = neighboringTableCell(table, current.row, current.col, dr, dc);
    if (next)
      this.doc.selectCell(selection.slideIndex, selection.shapeId, next.row, next.col, extend);
  }

  clearCellText(): void {
    const selection = this.doc.selection;
    if (selection.kind !== 'cell') return;
    const table = this.doc.shapeById(selection.slideIndex, selection.shapeId);
    if (!table) return;
    const cells = [
      ...tableCellsInRange(getTableCells(table), tableSelectionBlock(selection)),
    ].filter((cell) => getTableCellText(cell));
    if (!cells.length) return;
    this.doc.transact(t('Clear cell text'), () => {
      for (const cell of cells) setTableCellText(cell, '', { preserveFormatting: true });
    });
  }

  selectionLocked(): boolean {
    this.doc.version;
    return selectionLocked(this.doc.currentSlide, this.doc.selection);
  }

  lockObjects(shapes: readonly SlideShapeData[], locked: boolean): void {
    if (!shapes.length) return;
    this.doc.transact(t(locked ? 'Lock objects' : 'Unlock objects'), () =>
      setShapeLocked(shapes, locked),
    );
  }

  private selectedGeometry() {
    const items: { shape: SlideShapeData; bounds: ShapeBounds; visible: Rect; inverse: Matrix }[] =
      [];
    const slide = this.doc.currentSlide;
    if (!slide || this.selectionLocked()) return items;
    const scope = shapeScope(slide, selectedShapeId(this.doc.selection));
    const inverse = invert(scope.matrix);
    if (!inverse) return items;
    for (const shape of this.selectedShapes()) {
      const bounds = getShapeBoundsResolved(this.doc.pres, shape);
      if (!bounds) {
        this.toast('error', t('The selection contains an object without a position or size'));
        return [];
      }
      items.push({
        shape,
        bounds,
        visible: projectedBounds(
          { ...scope.place(bounds, getShapeRotation(shape)), rotation: getShapeRotation(shape) },
          scope.frame,
        ),
        inverse,
      });
    }
    return items;
  }

  /** Align visible edges to the chosen reference; one object always uses the slide. */
  alignSelection(
    alignment: 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom',
    reference: 'selection' | 'slide' = 'selection',
  ): void {
    const items = this.selectedGeometry();
    if (!items.length) return;
    const size = getSlideSize(this.doc.pres);
    const toSlide = items.length === 1 || reference === 'slide';
    if (toSlide && !size) {
      this.toast('error', t('Slide size is unavailable'));
      return;
    }
    const boxes = items.map((item) => item.visible);
    const left = toSlide ? 0 : Math.min(...boxes.map((b) => b.x));
    const top = toSlide ? 0 : Math.min(...boxes.map((b) => b.y));
    const right = toSlide ? size!.width : Math.max(...boxes.map((b) => b.x + b.w));
    const bottom = toSlide ? size!.height : Math.max(...boxes.map((b) => b.y + b.h));
    this.doc.transact(t('Align objects'), () => {
      for (const { shape, bounds, visible: b, inverse } of items) {
        let x: number = b.x;
        let y: number = b.y;
        if (alignment === 'left') x = left;
        if (alignment === 'center') x = (left + right - b.w) / 2;
        if (alignment === 'right') x = right - b.w;
        if (alignment === 'top') y = top;
        if (alignment === 'middle') y = (top + bottom - b.h) / 2;
        if (alignment === 'bottom') y = bottom - b.h;
        const origin = project(inverse, { x: 0, y: 0 });
        const delta = project(inverse, { x: x - b.x, y: y - b.y });
        setShapeBounds(shape, {
          ...bounds,
          x: emu(Math.round(bounds.x + delta.x - origin.x)),
          y: emu(Math.round(bounds.y + delta.y - origin.y)),
        });
      }
    });
  }

  /** The reference desktop app (Mac) includes the outer margins when distributing to the slide. */
  distributeSelection(direction: 'horizontal' | 'vertical'): void {
    const items = this.selectedGeometry();
    const toSlide = items.length === 1 || this.alignmentReference === 'slide';
    if (!items.length || (!toSlide && items.length < 3)) return;
    const size = getSlideSize(this.doc.pres);
    if (toSlide && !size) {
      this.toast('error', t('Slide size is unavailable'));
      return;
    }
    const axis = direction === 'horizontal' ? 'x' : 'y';
    const extent = direction === 'horizontal' ? 'w' : 'h';
    items.sort((a, b) => a.visible[axis] - b.visible[axis]);
    const first = items[0]!.visible;
    const last = items[items.length - 1]!.visible;
    const total = items.reduce((sum, item) => sum + item.visible[extent], 0);
    const gap = toSlide
      ? ((axis === 'x' ? size!.width : size!.height) - total) / (items.length + 1)
      : (last[axis] + last[extent] - first[axis] - total) / (items.length - 1);
    this.doc.transact(t('Distribute objects'), () => {
      let position: number = toSlide ? gap : first[axis];
      for (let index = 0; index < items.length; index++) {
        const { shape, bounds, visible: b, inverse } = items[index]!;
        if (toSlide || (index > 0 && index < items.length - 1)) {
          const origin = project(inverse, { x: 0, y: 0 });
          const delta = project(inverse, {
            x: axis === 'x' ? position - b.x : 0,
            y: axis === 'y' ? position - b.y : 0,
          });
          setShapeBounds(shape, {
            ...bounds,
            x: emu(Math.round(bounds.x + delta.x - origin.x)),
            y: emu(Math.round(bounds.y + delta.y - origin.y)),
          });
        }
        position += b[extent] + gap;
      }
    });
  }

  selectAll(): void {
    const selection = this.doc.selection;
    if (selection.kind !== 'cell') {
      this.selectAllShapes();
      return;
    }
    const table = this.doc.shapeById(selection.slideIndex, selection.shapeId);
    if (!table) return;
    const cells = getTableCells(table);
    const columns = cells[0]?.length ?? 0;
    if (!cells.length || !columns) return;
    this.doc.selectCell(selection.slideIndex, selection.shapeId, 0, 0);
    this.doc.selectCell(
      selection.slideIndex,
      selection.shapeId,
      cells.length - 1,
      columns - 1,
      true,
    );
  }

  selectAllShapes(): void {
    const slideIndex = this.doc.selection.slideIndex;
    const slide = this.doc.slideAt(slideIndex);
    if (!slide) return;
    const ids = shapeScope(slide, selectedShapeId(this.doc.selection)).shapes.map((s) =>
      getShapeId(s),
    );
    if (ids.length) this.doc.select({ kind: 'shape', slideIndex, shapeIds: ids });
  }

  /**
   * Copies the formatting of one selected object — paint, and the character
   * and paragraph formatting its text starts with. Text editing has its own
   * path in the canvas, which samples the selected range instead.
   */
  copyObjectFormat(): void {
    const shape = this.selectedShapes()[0];
    if (!shape) return;
    // The first run's effective format stands for the object's text, the way
    // the reference desktop app's own format painter treats a whole-object pickup.
    const character =
      textFormatsInRange(shape, { start: 0, end: Number.MAX_SAFE_INTEGER }, undefined, {
        pres: this.doc.pres,
        source: shape,
      })[0] ?? null;
    this.formatClipboard = readShapeFormat(this.doc.pres, shape, character);
    const limits = copiedFormatLimits(this.doc.pres, shape);
    this.toast(
      'info',
      limits.length
        ? `${t('Formatting copied')} — ${t('not copied')}: ${limits.map((limit) => t(limit)).join(', ')}`
        : t('Formatting copied'),
    );
  }

  /**
   * Inserts after the current slide using the layout
   * the reference desktop app picks for it (see `newSlideLayout`).
   */
  addNewSlide(): void {
    this.#leaveTemplate();
    const { pres, currentSlide, selection } = this.doc;
    const layout = currentSlide ? newSlideLayout(pres, currentSlide) : null;
    this.doc.transact(t('New slide'), () => {
      const added = layout ? addSlide(pres, { layout }) : addBlankSlide(pres);
      inheritHeaderFooter(pres, added, currentSlide);
      moveSlide(pres, added, selection.slideIndex + 1);
      this.doc.selectSlide(getSlides(pres).indexOf(added));
    });
  }

  /**
   * The slide show runs in the preview page around the editor; the standalone
   * editor has no stage to present on.
   */
  get canPresent(): boolean {
    return this.hostFrame;
  }

  /** Asks the preview page to present: full screen, in the window, or with presenter view. */
  present(action: 'start' | 'current' | 'reading' | 'presenter'): void {
    if (!this.canPresent) return;
    window.parent.postMessage(
      { type: 'editor-command', action, slide: this.doc.selection.slideIndex },
      window.location.origin,
    );
  }

  /** Pastes the copied formatting onto every selected object. */
  pasteObjectFormat(): void {
    const format = this.formatClipboard;
    const shapes = this.selectedShapes();
    if (!format || !shapes.length) return;
    this.doc.transact(t('Paste formatting'), () => {
      for (const shape of shapes) applyShapeFormat(shape, format);
    });
  }

  deleteSelection(): void {
    if (this.doc.selection.kind === 'cell') {
      this.clearCellText();
      return;
    }
    if (this.doc.selection.kind === 'slide') {
      this.invoke('removeSlide');
      return;
    }
    const shapes = this.selectedShapes();
    if (!shapes.length) return;
    this.doc.transact(t('Delete'), () => {
      for (const s of shapes) removeShape(s);
      this.doc.clearShapeSelection();
    });
  }

  /** Clone shapes onto `slide`, offset, and return the new ids. */
  #cloneOnto(shapes: SlideShapeData[], slideIndex: number, offset: number): number[] {
    const slide = this.doc.slideAt(slideIndex);
    if (!slide) return [];
    const newIds: number[] = [];
    for (const src of shapes) {
      const copy = copyShape(slide, src, { preserveGroupTransform: true });
      const b = getShapeBoundsResolved(this.doc.pres, copy);
      if (b) {
        setShapeBounds(copy, {
          x: emu(b.x + offset),
          y: emu(b.y + offset),
          w: b.w,
          h: b.h,
        });
      }
      newIds.push(getShapeId(copy));
    }
    return newIds;
  }

  duplicateSelection(): void {
    if (this.doc.selection.kind === 'slide') {
      this.invoke('duplicateSlide');
      return;
    }
    const shapes = this.selectedShapes();
    if (!shapes.length) return;
    const slideIndex = this.doc.selection.slideIndex;
    this.doc.transact(t('Duplicate'), () => {
      const newIds = this.#cloneOnto(shapes, slideIndex, PASTE_OFFSET);
      this.doc.select({ kind: 'shape', slideIndex, shapeIds: newIds });
    });
  }

  copySelection(): string | undefined {
    const sel = this.doc.selection;
    if (sel.kind === 'cell') {
      const table = this.doc.shapeById(sel.slideIndex, sel.shapeId);
      if (!table) return;
      const values = copyTableCellValues(table, sel);
      if (!values.length) return;
      this.#clipboard = { values };
      return serializeTableClipboard(values);
    }
    const ids = selectedShapeIds(sel);
    if (sel.kind !== 'slide' && !ids.length) return;
    if (!this.doc.slideAt(sel.slideIndex)) return;
    const content: ClipboardContent =
      sel.kind === 'slide'
        ? { kind: 'slides', slideIndices: selectedSlideIndices(sel) }
        : { kind: 'shapes', slideIndex: sel.slideIndex, shapeIds: [...ids] };
    // toBytes takes its snapshot synchronously, before a cut deletes the selection.
    const deck = this.doc.toBytes().then((bytes) => buildClipboardDeck(bytes, content));
    const id = Array.from(crypto.getRandomValues(new Uint8Array(CLIPBOARD_ID_BYTES)), (byte) =>
      byte.toString(16).padStart(2, '0'),
    ).join('');
    const clip: OwnClipboard = { id, kind: content.kind, deck, written: 'pending' };
    this.#clipboard = clip;
    // Attach a handler immediately; a later paste reports the captured failure.
    void deck.catch((error: Error) => this.toast('error', error.message));
    // Still inside the user gesture, which the browser requires for the write.
    // Without the system clipboard (no API, or permission denied), pastes in
    // this editor keep using the copy.
    writeSystemClipboard(id, deck).then(
      () => (clip.written = 'done'),
      () => (clip.written = 'failed'),
    );
  }

  cutSelection(): string | undefined {
    if (this.doc.selection.kind !== 'slide' && !this.selectedShapes().length) return;
    const text = this.copySelection();
    this.deleteSelection();
    return text;
  }

  /** Paste from a command (the context menu): reads the system clipboard through the async API. */
  async paste(): Promise<void> {
    const own = this.#clipboard;
    if (this.doc.selection.kind === 'cell') {
      if (own && 'values' in own) this.pasteCellValues(own.values);
      return;
    }
    let system: SystemClipboard | null = null;
    let denied = false;
    if (canReadSystemClipboard()) {
      try {
        system = await readSystemClipboard();
      } catch {
        // Permission denied or the page lost focus: this editor's own copy still pastes.
        denied = true;
      }
    }
    await this.#pasteFrom(system, denied);
  }

  /**
   * ⌘V / Ctrl+V outside text: the paste event's data, which needs no
   * permission. Another editor's copy is read back through the async API for
   * its payload; without access, its picture or text pastes instead.
   */
  async pasteFromEvent(data: DataTransfer): Promise<void> {
    let system = systemClipboardFromEvent(data);
    const own = this.#clipboard;
    const ownId = own && 'id' in own ? own.id : null;
    if (system.marker && system.marker.id !== ownId && canReadSystemClipboard()) {
      try {
        system = await readSystemClipboard();
      } catch {
        // Access denied: the event's renditions still paste.
      }
    }
    await this.#pasteFrom(system, false);
  }

  async #pasteFrom(system: SystemClipboard | null, denied: boolean): Promise<void> {
    const stored = this.#clipboard;
    const own = stored && 'id' in stored ? stored : null;
    const source = pasteSource(
      own,
      system && { id: system.marker?.id ?? null, empty: system.empty },
    );
    if (own && source === 'own') {
      await this.#pasteDeck({ kind: own.kind, pres: own.deck.then((deck) => deck.pres) });
      return;
    }
    if (!system || source === 'none') {
      if (denied) this.toast('error', t('Clipboard access was denied'));
      return;
    }
    if (system.deck && system.marker) {
      const pres = system.deck().then(loadPresentation);
      await this.#pasteDeck({ kind: system.marker.kind, pres });
    } else if (system.image) {
      await this.#pastePicture(system.image());
    } else {
      this.#pasteText(system.html, system.text);
    }
  }

  /** Slides go after the current slide; objects onto it, offset like a duplicate. */
  async #pasteDeck(deck: PasteDeck): Promise<void> {
    const targetPresentation = this.doc.pres;
    const targetSlide = this.doc.slideAt(this.doc.selection.slideIndex);
    if (!targetSlide && deck.kind !== 'slides') return;
    try {
      const source = await deck.pres;
      // New/Open or undo replaces the document. Never paste into a stale target.
      if (this.doc.pres !== targetPresentation) return;
      const slideIndex = targetSlide ? getSlides(targetPresentation).indexOf(targetSlide) : -1;
      if (targetSlide && slideIndex < 0) return;
      if (deck.kind === 'slides') {
        this.#leaveTemplate();
        this.doc.transact(t('Paste'), () => {
          const inserted: number[] = [];
          for (const sourceSlide of getSlides(source)) {
            const imported = importSlide(targetPresentation, sourceSlide);
            const at = slideIndex + 1 + inserted.length;
            moveSlide(targetPresentation, imported, at);
            inserted.push(at);
          }
          this.doc.select({
            kind: 'slide',
            slideIndex: inserted[0]!,
            slideIndices: inserted,
            anchorIndex: inserted[0],
          });
        });
        return;
      }
      const sources = clipboardShapes(source);
      this.doc.transact(t('Paste'), () => {
        const newIds = this.#cloneOnto(sources, slideIndex, PASTE_OFFSET);
        this.doc.select({ kind: 'shape', slideIndex, shapeIds: newIds });
      });
    } catch (error) {
      this.toast(
        'error',
        `${t('Paste')}: ${error instanceof Error ? error.message : String(error)}`,
      );
    }
  }

  /** A picture from another app, at its own size (shrunk to fit) in the middle of the slide. */
  async #pastePicture(blob: Promise<Blob>): Promise<void> {
    const target = this.doc.pres;
    const slide = this.doc.slideAt(this.doc.selection.slideIndex);
    if (!slide) return;
    try {
      const picture = await pastedPicture(await blob);
      if (this.doc.pres !== target) return;
      const size = getSlideSize(target) ?? DEFAULT_SLIDE;
      const natural = { w: picture.width * EMU_PER_PX, h: picture.height * EMU_PER_PX };
      const scale = Math.min(1, size.width / natural.w, size.height / natural.h);
      const w = natural.w * scale;
      const h = natural.h * scale;
      const slideIndex = getSlides(target).indexOf(slide);
      this.doc.transact(t('Paste'), () => {
        const shape = addSlideImage(slide, picture.bytes, {
          x: emu((size.width - w) / 2),
          y: emu((size.height - h) / 2),
          w: emu(w),
          h: emu(h),
        });
        this.doc.select({ kind: 'shape', slideIndex, shapeIds: [getShapeId(shape)] });
      });
    } catch (error) {
      this.toast(
        'error',
        `${t('Paste')}: ${error instanceof Error ? error.message : String(error)}`,
      );
    }
  }

  /** Text from another app as a new text box, keeping the formatting its HTML carries. */
  #pasteText(html: string, plain: string): void {
    const slide = this.doc.slideAt(this.doc.selection.slideIndex);
    const copied = parseHtmlTextClipboard(html, plain) ?? { text: plain, formats: [] };
    if (!slide || !copied.text.trim()) return;
    const slideIndex = this.doc.selection.slideIndex;
    this.doc.transact(t('Paste'), () => {
      const { x, y, w, h, text } = PASTED_TEXT_BOX;
      const box = addSlideTextBox(slide, { x: emu(x), y: emu(y), w: emu(w), h: emu(h), text });
      replayTextEdits(box, [
        { start: 0, end: getShapeText(box).length, text: copied.text, formats: copied.formats },
      ]);
      this.doc.select({ kind: 'shape', slideIndex, shapeIds: [getShapeId(box)] });
    });
  }

  /** Saves the selected slides (or the current one) as a separate `.pptx` download. */
  async downloadSelectedSlides(): Promise<void> {
    const slideIndices = selectedSlideIndices(this.doc.selection);
    if (!slideIndices.every((index) => this.doc.slideAt(index))) return;
    try {
      const deck = await buildClipboardDeck(await this.doc.toBytes(), {
        kind: 'slides',
        slideIndices,
      });
      downloadPptxBytes(deck.bytes, selectedSlidesFileName(this.doc.fileName, slideIndices));
    } catch (error) {
      this.toast('error', error instanceof Error ? error.message : String(error));
    }
  }

  pasteCellValues(values: string[][]): void {
    const selection = this.doc.selection;
    if (selection.kind !== 'cell' || !values.length) return;
    const table = this.doc.shapeById(selection.slideIndex, selection.shapeId);
    if (!table) return;
    const block = tableSelectionBlock(selection);
    if (!canPasteTableCells(table, block.row, block.col, values)) {
      this.toast('error', t('Split merged cells before pasting multiple cells'));
      return;
    }
    this.doc.transact(t('Paste table cells'), () => {
      pasteTableCells(table, block.row, block.col, values);
      this.doc.selectCell(selection.slideIndex, selection.shapeId, block.row, block.col);
      this.doc.selectCell(
        selection.slideIndex,
        selection.shapeId,
        block.row + values.length - 1,
        block.col + values.reduce((width, row) => Math.max(width, row.length), 0) - 1,
        true,
      );
    });
  }

  /**
   * Whether Paste can have something to paste: this editor's own copy, or a
   * system clipboard the browser lets the editor read (what it holds is only
   * known once read).
   */
  hasClipboard(): boolean {
    // Selected table cells paste only cells copied in this editor.
    if (this.doc.selection.kind === 'cell')
      return this.#clipboard != null && 'values' in this.#clipboard;
    return this.#clipboard != null || canReadSystemClipboard();
  }

  exitGroup(): boolean {
    const slide = this.doc.currentSlide;
    const parent = slide && shapeScope(slide, selectedShapeId(this.doc.selection)).parent;
    if (!parent) return false;
    this.doc.selectShape(this.doc.selection.slideIndex, getShapeId(parent));
    return true;
  }

  /** Move all selected shapes by a slide-space EMU delta as one undo step. */
  nudge(dxEmu: number, dyEmu: number): void {
    if (this.selectionLocked()) return;
    const shapes = this.selectedShapes();
    if (!shapes.length) return;
    const slide = this.doc.currentSlide;
    if (!slide) return;
    const inverse = invert(shapeScope(slide, selectedShapeId(this.doc.selection)).matrix);
    if (!inverse) return;
    const origin = project(inverse, { x: 0, y: 0 });
    const end = project(inverse, { x: dxEmu, y: dyEmu });
    dxEmu = end.x - origin.x;
    dyEmu = end.y - origin.y;
    this.doc.transact(t('Move'), () => {
      for (const s of shapes) {
        const b = getShapeBoundsResolved(this.doc.pres, s);
        if (!b) continue;
        setShapeBounds(s, {
          x: emu(b.x + dxEmu),
          y: emu(b.y + dyEmu),
          w: b.w,
          h: b.h,
        });
      }
    });
  }
}
