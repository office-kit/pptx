// What each menu-bar item does, keyed by the ids in core/menubar-native.ts.
// Every item reaches an existing editor command. Items the editor can never
// perform are left out of the menus; items unavailable in the current state
// are disabled with the reason as their tooltip. The same lookup drives both
// the menus and their keyboard shortcuts.

import { getShapeKind, getShapeText } from '@office-kit/pptx';
import type { EditorController } from '../core/controller.svelte.ts';
import { eventTarget } from '../core/dom-root.ts';
import { NATIVE_MENUBAR, type NativeMenu } from '../core/menubar-native.ts';
import { menuItemForKey, parseShortcut, isModifiedChord } from '../core/menubar-shortcuts.ts';
import { pruneMenus } from '../core/menubar-visible.ts';
import {
  alignParagraphs,
  canAlignParagraphs,
  paragraphAlignment,
} from '../core/paragraph-alignment.ts';
import { targetParagraphProperties } from '../core/paragraph-targets.ts';
import { selectedShapeIds } from '../core/selection.ts';
import { getLocale, t } from '../i18n/i18n.svelte.ts';

export interface MenuCommand {
  readonly run?: () => void;
  readonly disabled?: boolean;
  /** Why a disabled item is unavailable (an English message key). */
  readonly reason?: string;
  /** A check mark; undefined for items that never show one. */
  readonly checked?: boolean;
  /** One of a set of mutually exclusive choices (View ▸ Normal …). */
  readonly radio?: boolean;
  /** Replaces the native label, already localized (Edit ▸ Undo <edit> …). */
  readonly label?: string;
}

/** What only the title bar can do: it owns the file input and the host's save. */
export interface MenuHost {
  save(): void;
  download(): void;
  open(): void;
  newPresentation(): void;
  readonly fullScreen: boolean;
  toggleFullScreen(): void;
}

const FEEDBACK = 'help/feedback';

const unavailable = (reason: string): MenuCommand => ({ disabled: true, reason });

// Reasons shared by several items.
const SLIDE_SHOW_HOST = 'The slide show runs in the preview page around the editor.';
const OUTLINE_PASTE = 'Press ⌘V to paste into the outline.';
const SLIDE_TEXT = 'Edit the text on the slide to use this.';

const ORDER: Readonly<Record<string, string>> = {
  'arrange/bring-to-front': 'bringShapeToFront',
  'arrange/send-to-back': 'sendShapeToBack',
  'arrange/bring-forward': 'bringShapeForward',
  'arrange/send-backward': 'sendShapeBackward',
  'arrange/group': 'groupShapes',
  'arrange/ungroup': 'ungroupShapes',
};

const VIEWS: Readonly<Record<string, EditorController['viewMode']>> = {
  'view/normal': 'normal',
  'view/slide-sorter': 'sorter',
  'view/outline-view': 'outline',
  'view/master/slide-master': 'slideMaster',
};

const PARAGRAPH_ALIGN: Readonly<Record<string, string>> = {
  'format/alignment/align-left': 'left',
  'format/alignment/center': 'center',
  'format/alignment/align-right': 'right',
};

// Items the editor can never perform: it has no counterpart, or a browser
// page cannot do them.
const HIDDEN = new Set([
  'file/new-from-template',
  'file/close',
  'file/print',
  'edit/paste-special',
  'edit/find/find-next',
  'edit/find/find-previous',
  'edit/toggle-drawing',
  'view/notes-page',
  'view/ribbon',
  'view/master/handout-master',
  'view/master/notes-master',
  'format/animation-painter',
  'tools/thesaurus',
  'help/editor-help',
  'file/open-recent/more',
  'window/minimize',
]);

// What the menu shows: only what has no button, panel or context menu of its own.
// The other items keep their shortcuts.
const IN_MENU = new Set([
  'file/new-presentation',
  'file/open',
  'file/save',
  'file/save-as',
  'file/compress-pictures',
  'file/page-setup',
  'file/properties',
  'view/outline-view',
  'view/show-slides',
  'view/enter-full-screen',
  'slide-show/play-from-start',
  'slide-show/play-from-current-slide',
  'slide-show/presenter-view',
  'slide-show/set-up-show',
  FEEDBACK,
]);
const IN_MENU_GROUPS = ['file', 'view', 'slide-show', 'help'];
const isShown = (id: string): boolean => IN_MENU.has(id) || IN_MENU_GROUPS.includes(id);

// Help ▸ Feedback is only there when the host gives the editor a feedback URL
// (the internal dev mount does).
const MENUS = {
  en: pruneMenus(NATIVE_MENUBAR.en, (id) => !isShown(id)),
  ja: pruneMenus(NATIVE_MENUBAR.ja, (id) => !isShown(id)),
};
const MENUS_WITHOUT_FEEDBACK = {
  en: pruneMenus(MENUS.en, (id) => id === FEEDBACK),
  ja: pruneMenus(MENUS.ja, (id) => id === FEEDBACK),
};

/** The menus under the menu button. */
export function visibleMenus(editor: EditorController): readonly NativeMenu[] {
  return (editor.feedbackUrl === undefined ? MENUS_WITHOUT_FEEDBACK : MENUS)[getLocale()];
}

/**
 * Every menu item, for keyboard shortcuts: a hidden item's shortcut still
 * resolves, so the browser does not act on it (⌘P would print the page).
 */
export function nativeMenus(): readonly NativeMenu[] {
  return NATIVE_MENUBAR[getLocale()];
}

/** The command behind a menu-bar item in the editor's current state. */
export function menuCommand(editor: EditorController, host: MenuHost, id: string): MenuCommand {
  const doc = editor.doc;
  const text = editor.inlineTextFormat;
  const slide = doc.currentSlide;
  const shapes = editor.selectedShapes();
  const shapeSelected = !text && doc.selection.kind === 'shape' && shapes.length > 0;
  const objectSelected = !!text || doc.selection.kind === 'cell' || shapes.length > 0;
  const locked = editor.selectionLocked();
  const run = (command: string, args?: Record<string, unknown>): MenuCommand => ({
    disabled: !editor.canRun(command),
    run: () => editor.runOrPrompt(command, args),
  });
  const present = (action: Parameters<EditorController['present']>[0]): MenuCommand =>
    editor.canPresent ? { run: () => editor.present(action) } : unavailable(SLIDE_SHOW_HOST);

  if (HIDDEN.has(id)) return { disabled: true };
  if (id in VIEWS) {
    const mode = VIEWS[id]!;
    return {
      radio: true,
      checked: editor.viewMode === mode,
      run: () => editor.setViewMode(mode),
    };
  }
  if (id in ORDER) return { ...run(ORDER[id]!), run: () => editor.invoke(ORDER[id]!) };
  if (id in PARAGRAPH_ALIGN) {
    const value = PARAGRAPH_ALIGN[id]!;
    const enabled = canAlignParagraphs(editor);
    return {
      disabled: !enabled || locked,
      checked: enabled && paragraphAlignment(editor) === value,
      run: () => alignParagraphs(editor, value),
    };
  }

  const guides = editor.guidesVisible();
  const saveView = (update: Partial<{ grid: boolean; smart: boolean; drawing: boolean }>) =>
    editor.view.save({
      grid: editor.view.grid,
      smart: editor.view.smart,
      drawing: guides,
      ...update,
    });
  const sorter = editor.viewMode === 'sorter';
  const hasText =
    !!text ||
    doc.selection.kind === 'cell' ||
    shapes.some((shape) => getShapeKind(shape) === 'shape' && getShapeText(shape).length > 0);
  const paragraphs = targetParagraphProperties(editor).length > 0 && !locked;
  const canCopy =
    !!text || doc.selection.kind === 'slide' || selectedShapeIds(doc.selection).length > 0;

  switch (id) {
    // File
    case 'file/new-presentation':
      return { run: host.newPresentation };
    case 'file/open':
      return { run: host.open };
    case 'file/save':
      return { run: host.save };
    case 'file/save-as':
      return { run: host.download };
    case 'file/compress-pictures':
      return { run: () => (editor.activeDialog = 'compressPictures') };
    case 'file/page-setup':
      return run('setSlideSize');
    case 'file/properties':
      return run('setCoreProperties');

    // Edit
    case 'edit/undo':
      return {
        disabled: !doc.canUndo,
        run: () => void doc.undo(),
      };
    case 'edit/repeat':
      return {
        disabled: !doc.canRedo,
        run: () => void doc.redo(),
      };
    case 'edit/cut':
    case 'edit/copy': {
      const action = id === 'edit/cut' ? 'cut' : 'copy';
      if (text) {
        const clipboard = text.clipboard;
        return {
          disabled: text.hasSelection === false,
          run: () => (clipboard ? clipboard(action) : document.execCommand(action)),
        };
      }
      return {
        disabled: !canCopy,
        run: () => void (action === 'cut' ? editor.cutSelection() : editor.copySelection()),
      };
    }
    case 'edit/paste':
      if (!text) return { run: () => void editor.paste() };
      return text.clipboard ? { run: () => text.clipboard!('paste') } : unavailable(OUTLINE_PASTE);
    case 'edit/paste-and-match-formatting':
      if (!text) return unavailable('Paste and Match Formatting pastes into text being edited.');
      return text.pastePlain ? { run: text.pastePlain } : unavailable(OUTLINE_PASTE);
    case 'edit/select-all':
      return {
        disabled: !slide,
        run: () => (text ? document.execCommand('selectAll') : editor.selectAll()),
      };
    case 'edit/duplicate':
      return {
        disabled: !(shapeSelected || doc.selection.kind === 'slide'),
        run: () => editor.duplicateSelection(),
      };
    case 'edit/find':
      return {};
    case 'edit/find/find':
    case 'edit/find/advanced-find':
    case 'edit/find/replace':
      return { run: () => editor.runOrPrompt('replaceTextInPresentation') };

    // View
    // Without a host viewer, Reading View is the editor's own full-window mode.
    case 'view/reading-view':
      return { run: () => editor.openReadingView() };
    case 'view/presenter-view':
      return present('presenter');
    case 'view/slide-show':
      return present('start');
    case 'view/show-slides':
      return {
        disabled: sorter,
        run: () => (editor.thumbnailsVisible = !editor.thumbnailsVisible),
      };
    case 'view/master':
      return {};
    case 'view/grid-and-guides':
    case 'view/zoom':
      return {};
    case 'view/grid-and-guides/guides':
      return { disabled: sorter, checked: guides, run: () => saveView({ drawing: !guides }) };
    case 'view/grid-and-guides/gridlines':
      return {
        disabled: sorter,
        checked: editor.view.grid,
        run: () => saveView({ grid: !editor.view.grid }),
      };
    case 'view/zoom/fit-to-window':
      return { run: () => editor.zoomFit() };
    case 'view/zoom/zoom-in':
      return { run: () => editor.zoomIn() };
    case 'view/zoom/zoom-out':
      return { run: () => editor.zoomOut() };
    case 'view/enter-full-screen':
      return {
        disabled: typeof document === 'undefined' || !document.fullscreenEnabled,
        reason: 'The browser does not allow full screen here.',
        label: host.fullScreen ? t('Exit Full Screen') : undefined,
        run: host.toggleFullScreen,
      };

    // Insert
    case 'insert/new-slide':
      return {
        disabled: !editor.canRun('addSlide') && !editor.canRun('addBlankSlide'),
        run: () => editor.addNewSlide(),
      };
    case 'insert/duplicate-slide':
      return { disabled: !slide, run: () => editor.invoke('duplicateSlide') };
    case 'insert/comment':
      return run('addSlideComment');
    case 'insert/hyperlink':
      if (text) {
        if (!text.hyperlink) return unavailable(SLIDE_TEXT);
        return text.hasSelection
          ? { run: text.hyperlink }
          : unavailable('Select the text to link first.');
      }
      return run('setShapeHyperlink');

    // Format
    case 'format/font':
      return {
        disabled: !hasText,
        run: () => editor.openFontDialog('font', text?.element?.()),
      };
    case 'format/paragraph':
      return { disabled: !paragraphs, run: () => editor.openParagraphDialog(text?.element?.()) };
    case 'format/alignment':
      return {};
    case 'format/pick-up-object-style':
      if (text) return text.pickUpStyle ? { run: text.pickUpStyle } : unavailable(SLIDE_TEXT);
      return { disabled: !shapeSelected, run: () => editor.copyObjectFormat() };
    case 'format/apply-object-style':
      if (text) return text.applyStyle ? { run: text.applyStyle } : unavailable(SLIDE_TEXT);
      return shapeSelected ? { run: () => editor.pasteObjectFormat() } : { disabled: true };
    case 'format/slide-background':
      return { disabled: !slide, run: () => editor.showBackgroundFormat() };
    case 'format/crop':
      // The command also accepts picture-filled shapes; Crop is for pictures.
      return shapeSelected && shapes.every((shape) => getShapeKind(shape) === 'picture')
        ? run('setShapeImageCrop')
        : { disabled: true };
    case 'format/format-object':
      return { disabled: !objectSelected, run: () => editor.showShapeFormat() };

    // Arrange
    case 'arrange/regroup':
      return { disabled: !editor.canRegroup(), run: () => editor.regroupSelection() };
    case 'arrange/selection-pane':
      return {
        run: () => {
          editor.setViewMode('normal');
          editor.selectionPaneVisible = !editor.selectionPaneVisible;
        },
      };

    // Slide Show
    case 'slide-show/play-from-start':
      return present('start');
    case 'slide-show/play-from-current-slide':
      return present('current');
    case 'slide-show/presenter-view':
      return present('presenter');
    case 'slide-show/set-up-show':
      return { run: () => (editor.activeDialog = 'showProperties') };

    // Help
    case FEEDBACK: {
      // Not in the menus without a URL (see nativeMenus).
      const url = editor.feedbackUrl;
      return url === undefined
        ? { disabled: true }
        : { run: () => void window.open(url, '_blank', 'noopener') };
    }
  }
  throw new Error(`Menu item ${id} has no command`);
}

// While text is being edited these keys belong to the text: the browser's
// clipboard and undo, and ⌘↩, which ends editing as it always has here.
const TEXT_KEYS = new Set([
  'edit/undo',
  'edit/repeat',
  'edit/cut',
  'edit/copy',
  'edit/paste',
  'edit/select-all',
  'slide-show/play-from-current-slide',
]);

// The window keymap (EditorApp) keeps undo, the clipboard and Select All: the
// clipboard runs through the browser's copy/paste events for table cells.
const WINDOW_KEYS = new Set([
  'edit/undo',
  'edit/repeat',
  'edit/cut',
  'edit/copy',
  'edit/paste',
  'edit/select-all',
]);

// Commands that act on the whole document still work from a text field
// (notes, the outline, a pane's input); the rest would target the slide.
const DOCUMENT_SCOPE = [
  'file/',
  'view/normal',
  'view/slide-sorter',
  'view/outline-view',
  'view/reading-view',
  'view/slide-show',
  'view/master/',
  'slide-show/',
  'edit/find/',
  'insert/new-slide',
  'help/',
];

/**
 * Whether the slide's text editor should let a key reach the menu bar: menu
 * shortcuts with ⌘ or ⌃ act on the selected text, except the keys the text
 * itself owns.
 */
export function menuKeyLeavesText(event: KeyboardEvent): boolean {
  const item = menuItemForKey(nativeMenus(), event);
  if (!item || TEXT_KEYS.has(item.id)) return false;
  const chord = parseShortcut(item.shortcut!);
  return chord !== null && isModifiedChord(chord);
}

/** Runs the menu item a key event names. Returns true when the key was taken. */
export function runMenuKey(
  editor: EditorController,
  host: MenuHost,
  event: KeyboardEvent,
): boolean {
  if (
    event.isComposing ||
    event.defaultPrevented ||
    editor.activeDialog ||
    !editor.ownsEvent(event)
  )
    return false;
  const item = menuItemForKey(nativeMenus(), event);
  if (!item || WINDOW_KEYS.has(item.id)) return false;
  const origin = eventTarget(event);
  const target = origin instanceof HTMLElement ? origin : null;
  const inText = !!target?.closest('.inline-edit-shell') && !!editor.inlineTextFormat;
  const typing =
    !!target && (target.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName));
  if (inText && TEXT_KEYS.has(item.id)) return false;
  if (typing && !inText && !DOCUMENT_SCOPE.some((scope) => item.id.startsWith(scope))) return false;
  const chord = parseShortcut(item.shortcut!)!;
  const command = menuCommand(editor, host, item.id);
  if (command.disabled || !command.run) {
    // A disabled command still keeps ⌘/⌃ keys from the browser (⌘D would
    // bookmark the page); plain keys go on to whatever has focus.
    if (isModifiedChord(chord)) event.preventDefault();
    return isModifiedChord(chord);
  }
  event.preventDefault();
  command.run();
  return true;
}
