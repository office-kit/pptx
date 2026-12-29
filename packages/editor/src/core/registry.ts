// The command registry — where the capability manifest becomes executable.
//
// Every capability in the manifest is turned into a Command that:
//   - knows its operand and can resolve it from the live selection,
//   - reports whether it can run given the current selection, and
//   - executes by calling the *real* library function by name, inside an
//     undoable transaction, and post-processes the result (e.g. selecting a
//     newly created shape).
//
// Manifest coverage proves command discovery. Selection bindings and browser
// tests separately verify that a user can execute an editing workflow.

import { selectionLocked } from './shape-locks.ts';
import type { RegroupHistory } from './regroup-history.ts';
import { shapeScope } from '../canvas/group-space.ts';
import * as pptx from '@office-kit/pptx';
import type { PresentationData, SlideData, SlideShapeData } from '@office-kit/pptx';
import { capabilities, capabilityById } from '../manifest/index.ts';
import type { ResolvedCapability } from '../manifest/types.ts';
import type { Selection } from './selection.ts';
import { availableOperands, selectedSlideIndices, selectedShapeId } from './selection.ts';

/** A dynamic view of the library so we can dispatch by capability id. */
const lib = pptx as unknown as Record<string, (...args: unknown[]) => unknown>;

/**
 * The document surface the registry needs — the structural subset of
 * `EditorDocument` that command dispatch touches. Declared here (not imported
 * from `document.svelte.ts`) so the registry — and the coverage/smoke tests that
 * import it — stay free of Svelte-rune modules, which the root `tsc` can't parse.
 */
export interface CommandDoc {
  readonly selection: Selection;
  readonly regroupHistory: RegroupHistory;
  readonly pres: PresentationData;
  readonly slides: ReadonlyArray<SlideData>;
  slideAt(index: number): SlideData | null;
  shapeById(slideIndex: number, id: number): SlideShapeData | null;
  select(selection: Selection): void;
  selectShape(slideIndex: number, id: number): void;
  selectSlide(index: number): void;
  transact<T>(label: string, fn: () => T): T;
  setDocumentSetting(fn: () => void): void;
  /**
   * Slide Master view's selection: the master (its part name) and the layout
   * part it shows, or `null` for the master itself. Absent outside that view,
   * where layout edits follow the current slide.
   */
  readonly layoutTarget?: {
    readonly master: string | null;
    readonly partName: string | null;
  } | null;
}

export interface CommandContext {
  readonly doc: CommandDoc;
}

/** The concrete target object a capability operates on, resolved from selection. */
export interface CellTarget {
  readonly table: unknown;
  readonly row: number;
  readonly col: number;
}

export class CommandError extends Error {}

export interface Command {
  readonly capability: ResolvedCapability;
  /** Args this command still needs from the user (operand param dropped). */
  readonly params: ResolvedCapability['params'];
  /** True if the current selection can supply this command's operand. */
  canRun(ctx: CommandContext): boolean;
  /**
   * Execute with the given named arguments. Runs inside `doc.transact`, calls
   * the library function, and applies result-selection side effects.
   */
  run(ctx: CommandContext, args: Record<string, unknown>): unknown;
}

/** Resolve the object a capability's first parameter expects, from selection. */
function resolveOperand(doc: CommandDoc, cap: ResolvedCapability): unknown {
  const sel = doc.selection;
  switch (cap.operand) {
    case 'presentation':
      return doc.pres;
    case 'slide':
      return doc.slideAt(sel.slideIndex);
    case 'shape': {
      const id = selectedShapeId(sel);
      return id == null ? null : doc.shapeById(sel.slideIndex, id);
    }
    case 'cell': {
      if (sel.kind !== 'cell') return null;
      const table = doc.shapeById(sel.slideIndex, sel.shapeId);
      if (!table) return null;
      try {
        return (lib.getTableCell as (t: unknown, r: number, c: number) => unknown)(
          table,
          sel.row,
          sel.col,
        );
      } catch {
        return null;
      }
    }
  }
}

/** Order the user-supplied named args to positional args. `cap.params` already
 *  excludes the operand, so this maps every entry. */
function orderArgs(cap: ResolvedCapability, args: Record<string, unknown>): unknown[] {
  return cap.params.map((p) => args[p.name]);
}

/** After a mutating call, if it produced a shape/slide, select it. */
function applyResultSelection(doc: CommandDoc, cap: ResolvedCapability, result: unknown): void {
  if (result == null || typeof result !== 'object') return;
  const ret = cap.returns;
  try {
    if (ret.includes('SlideShapeData')) {
      const id = (lib.getShapeId as (s: unknown) => number)(result);
      doc.selectShape(doc.selection.slideIndex, id);
    } else if (ret.includes('SlideData')) {
      const slides = pptx.getSlides(doc.pres);
      const idx = slides.indexOf(result as never);
      if (idx >= 0) doc.selectSlide(idx);
    }
  } catch {
    // Result-selection is a convenience; never fail the command over it.
  }
}

// Appearance edits share arguments across a selection; content replacement and
// structural commands keep their own operand/selection semantics.
const selectionAppearanceCommands = new Set([
  'setShapeFlip',
  'setShapeRotation',
  'setShapeFill',
  'setShapeGradientFill',
  'setShapePatternFill',
  'setShapeImageFill',
  'setShapeNoFill',
  'setShapeSlideBackgroundFill',
  'setShapeStroke',
  'setShapeNoStroke',
  'setShapeStrokeDash',
  'setShapeStrokeArrow',
  'setShapeStrokeCap',
  'setShapeStrokeJoin',
  'setShapeStrokeCompound',
  'setShapeStrokeSketch',
  'setShapeShadow',
  'setShapeGlow',
  'setShapeTextFormat',
  'setShapeAlignment',
  'setShapeTextAnchor',
]);

const geometryCommands = new Set([
  'setShapeBounds',
  'setShapePosition',
  'setShapeSize',
  'setShapeRotation',
  'setShapeFlip',
  'setShapePreset',
  'setShapeAdjustValues',
  'setShapeCustomGeometry',
  'resetShapeVideoFormatting',
]);

class ManifestCommand implements Command {
  readonly capability: ResolvedCapability;
  constructor(cap: ResolvedCapability) {
    this.capability = cap;
  }

  get params(): ResolvedCapability['params'] {
    return this.capability.params;
  }

  canRun(ctx: CommandContext): boolean {
    const cap = this.capability;
    if (
      geometryCommands.has(cap.id) &&
      selectionLocked(ctx.doc.slideAt(ctx.doc.selection.slideIndex), ctx.doc.selection)
    )
      return false;
    if (!cap.takesOperand) return true; // factory/package ops always available
    if (!availableOperands(ctx.doc.selection).has(cap.operand)) return false;
    const operand = resolveOperand(ctx.doc, cap);
    if (cap.id === 'resetShapeVideoFormatting') {
      if (operand == null) return false;
      const media = pptx.getShapeMedia(operand as SlideShapeData);
      return media?.kind === 'video';
    }
    return operand != null || cap.operand === 'presentation';
  }

  run(ctx: CommandContext, args: Record<string, unknown>): unknown {
    const cap = this.capability;
    const fn = lib[cap.id];
    if (typeof fn !== 'function') {
      throw new CommandError(`Library function "${cap.id}" is not callable.`);
    }
    const positional = orderArgs(cap, args);
    return ctx.doc.transact(cap.labelEn, () => {
      let result: unknown;
      const selection = ctx.doc.selection;
      if (selection.kind === 'shape' && selectionAppearanceCommands.has(cap.id)) {
        const slide = ctx.doc.slideAt(selection.slideIndex);
        if (!slide) throw new CommandError('No slide selected.');
        const selected = new Set(selection.shapeIds);
        const shapes = pptx
          .getSlideShapes(slide)
          .filter((shape) => selected.has(pptx.getShapeId(shape)));
        // Check text eligibility before touching any object in a mixed selection.
        if (
          cap.id === 'setShapeTextFormat' ||
          cap.id === 'setShapeAlignment' ||
          cap.id === 'setShapeTextAnchor'
        ) {
          for (const shape of shapes) pptx.getShapeParagraphCount(shape);
        }
        for (const shape of shapes) fn(shape, ...positional);
        return;
      }
      if (cap.takesOperand) {
        const operand = resolveOperand(ctx.doc, cap);
        if (operand == null && cap.operand !== 'presentation') {
          throw new CommandError(`No ${cap.operand} selected for "${cap.id}".`);
        }
        result = fn(operand, ...positional);
      } else {
        result = fn(...positional);
      }
      applyResultSelection(ctx.doc, cap, result);
      return result;
    });
  }
}

// Slide operations need both the presentation and the active slide. Keep these
// bindings here so ribbon, palette and navigator expose the same commands.
const activeSlideCommands = new Set([
  'applySlideBackgroundToAll',
  'duplicateSlide',
  'removeSlide',
  'moveSlide',
  'duplicateSlideAt',
  'resetSlidePlaceholderGeometry',
  'resetSlideLayout',
  'resetSlidePlaceholderTextFormatting',
  'addMissingSlidePlaceholders',
]);
class SlideCommand extends ManifestCommand {
  override get params(): ResolvedCapability['params'] {
    return super.params.filter((param) => param.name !== 'slide');
  }

  override canRun(ctx: CommandContext): boolean {
    // The slide behind an open template is out of sight.
    if (ctx.doc.layoutTarget) return false;
    return (
      this.capability.id === 'addBlankSlide' ||
      this.capability.id === 'addSlide' ||
      ctx.doc.slideAt(ctx.doc.selection.slideIndex) !== null
    );
  }

  override run(ctx: CommandContext, args: Record<string, unknown>): unknown {
    const doc = ctx.doc;
    const index = doc.selection.slideIndex;
    const slide = doc.slideAt(index);
    const id = this.capability.id;
    const indices = selectedSlideIndices(doc.selection);
    const selected = indices
      .map((i) => doc.slideAt(i))
      .filter((item): item is SlideData => item !== null);
    if (id !== 'addBlankSlide' && id !== 'addSlide' && !slide)
      throw new CommandError('No slide selected.');
    return doc.transact(this.capability.labelEn, () => {
      switch (id) {
        case 'applySlideBackgroundToAll':
          pptx.applySlideBackgroundToAll(doc.pres, slide!);
          return;
        case 'addSlide':
        case 'addBlankSlide': {
          const options = args.options;
          const layout =
            id === 'addSlide' &&
            options &&
            typeof options === 'object' &&
            'layout' in options &&
            options.layout &&
            typeof options.layout === 'object'
              ? pptx
                  .getSlideLayouts(doc.pres)
                  .find(
                    (item) =>
                      pptx.getSlideLayoutPartName(item) ===
                      pptx.getSlideLayoutPartName(options.layout as pptx.SlideLayoutData),
                  )
              : undefined;
          if (id === 'addSlide' && !layout) throw new CommandError('Choose a slide layout.');
          const added = layout ? pptx.addSlide(doc.pres, { layout }) : pptx.addBlankSlide(doc.pres);
          pptx.moveSlide(doc.pres, added, index + 1);
          doc.selectSlide(Math.min(index + 1, pptx.getSlides(doc.pres).length - 1));
          return pptx.getSlides(doc.pres)[doc.selection.slideIndex];
        }
        case 'addMissingSlidePlaceholders':
          return selected.reduce(
            (count, target) => count + pptx.addMissingSlidePlaceholders(target),
            0,
          );
        case 'resetSlidePlaceholderTextFormatting':
          return selected.reduce(
            (count, target) => count + pptx.resetSlidePlaceholderTextFormatting(target),
            0,
          );
        case 'resetSlideLayout':
          return selected.reduce((count, target) => count + pptx.resetSlideLayout(target), 0);
        case 'resetSlidePlaceholderGeometry':
          return selected.reduce(
            (count, target) => count + pptx.resetSlidePlaceholderGeometry(target),
            0,
          );
        case 'duplicateSlide':
        case 'duplicateSlideAt': {
          const at = id === 'duplicateSlide' ? indices[indices.length - 1]! + 1 : args.atIndex;
          if (typeof at !== 'number' || !Number.isInteger(at))
            throw new CommandError('Slide position must be an integer.');
          const start = Math.max(0, Math.min(at, doc.slides.length));
          const duplicates = selected.map((source, offset) =>
            pptx.duplicateSlideAt(doc.pres, start + offset, source),
          );
          doc.select({
            kind: 'slide',
            slideIndex: start,
            slideIndices: duplicates.map((_, offset) => start + offset),
            anchorIndex: start,
          });
          return duplicates[0];
        }
        case 'removeSlide':
          for (const source of [...selected].reverse()) pptx.removeSlide(doc.pres, source);
          doc.selectSlide(indices[0]!);
          return;
        case 'moveSlide': {
          const at = args.toIndex;
          if (typeof at !== 'number' || !Number.isInteger(at))
            throw new CommandError('Slide position must be an integer.');
          const start = Math.max(0, Math.min(at, doc.slides.length - selected.length));
          const names = selected.map(pptx.getSlidePartName);
          const moving = new Set(names);
          const remaining = doc.slides
            .map(pptx.getSlidePartName)
            .filter((name) => !moving.has(name));
          remaining.splice(start, 0, ...names);
          const rank = new Map(remaining.map((name, index) => [name, index]));
          pptx.sortSlides(
            doc.pres,
            (a, b) => rank.get(pptx.getSlidePartName(a))! - rank.get(pptx.getSlidePartName(b))!,
          );
          doc.select({
            kind: 'slide',
            slideIndex: start,
            slideIndices: selected.map((_, offset) => start + offset),
            anchorIndex: start,
          });
          return;
        }
        default:
          throw new CommandError(`Unknown slide command: ${id}`);
      }
    });
  }
}

function selectedSiblingShapes(doc: CommandDoc): SlideShapeData[] {
  const selection = doc.selection;
  const slide = doc.slideAt(selection.slideIndex);
  if (!slide || selection.kind !== 'shape') return [];
  const ids = new Set(selection.shapeIds);
  // A user can select front to back. Keep the existing stacking order.
  const siblings = shapeScope(slide, selection.shapeIds[0] ?? null).shapes;
  const shapes = siblings.filter((shape) => ids.has(pptx.getShapeId(shape)));
  // Reject mixed hierarchy selections instead of changing only a subset.
  return shapes.length === ids.size ? shapes : [];
}

const stackingCommands = new Map<string, (shapes: readonly SlideShapeData[]) => void>([
  ['bringShapeToFront', pptx.bringShapeToFront],
  ['sendShapeToBack', pptx.sendShapeToBack],
  ['bringShapeForward', pptx.bringShapeForward],
  ['sendShapeBackward', pptx.sendShapeBackward],
]);

class StackingCommand extends ManifestCommand {
  private shapes(doc: CommandDoc): SlideShapeData[] {
    const selection = doc.selection;
    if (selection.kind !== 'cell') return selectedSiblingShapes(doc);
    const table = doc.shapeById(selection.slideIndex, selection.shapeId);
    return table ? [table] : [];
  }

  override canRun({ doc }: CommandContext): boolean {
    return this.shapes(doc).length > 0;
  }

  override run({ doc }: CommandContext): void {
    const shapes = this.shapes(doc);
    if (shapes.length === 0) throw new CommandError('Select shapes in the same parent container.');
    doc.transact(this.capability.labelEn, () => stackingCommands.get(this.capability.id)!(shapes));
  }
}

/** Group commands consume the selection, never a JSON representation of shapes. */
class GroupCommand extends ManifestCommand {
  override get params(): ResolvedCapability['params'] {
    return super.params.filter((param) => param.name !== 'shapes');
  }

  override canRun({ doc }: CommandContext): boolean {
    const shapes = selectedSiblingShapes(doc);
    if (selectionLocked(doc.slideAt(doc.selection.slideIndex), doc.selection)) return false;
    return this.capability.id === 'groupShapes'
      ? shapes.length >= 2
      : shapes.some((shape) => pptx.getShapeKind(shape) === 'group');
  }

  override run({ doc }: CommandContext, args: Record<string, unknown>): unknown {
    if (!this.canRun({ doc }))
      throw new CommandError('Select shapes to group or a group to ungroup.');
    const shapes = selectedSiblingShapes(doc);
    let name: string | undefined;
    if (args.opts !== undefined) {
      if (typeof args.opts !== 'object' || args.opts === null)
        throw new CommandError('Group options must be an object.');
      if ('name' in args.opts) {
        if (typeof args.opts.name !== 'string') throw new CommandError('Group name must be text.');
        name = args.opts.name;
      }
    }
    return doc.transact(this.capability.labelEn, () => {
      if (this.capability.id === 'groupShapes') {
        const group = pptx.groupShapes(shapes, name === undefined ? {} : { name });
        doc.regroupHistory.forget(doc.slideAt(doc.selection.slideIndex)!, shapes);
        doc.selectShape(doc.selection.slideIndex, pptx.getShapeId(group));
        return group;
      }
      const children = shapes.flatMap((shape) => {
        if (pptx.getShapeKind(shape) !== 'group') return [shape];
        const members = [...pptx.ungroupShapes(shape)];
        doc.regroupHistory.remember(doc.slideAt(doc.selection.slideIndex)!, members);
        return members;
      });
      doc.select({
        kind: 'shape',
        slideIndex: doc.selection.slideIndex,
        shapeIds: children.map(pptx.getShapeId),
      });
      return children;
    });
  }
}

function selectedChart(doc: CommandDoc): pptx.SlideChartData | undefined {
  const selection = doc.selection;
  if (selection.kind !== 'shape' || selection.shapeIds.length !== 1) return undefined;
  const slide = doc.slideAt(selection.slideIndex);
  return slide
    ? pptx
        .getSlideCharts(slide)
        .find((chart) => pptx.getShapeId(chart.shape) === selection.shapeIds[0])
    : undefined;
}

class ChartCommand extends ManifestCommand {
  override get params(): ResolvedCapability['params'] {
    return super.params.filter((param) => param.name !== 'chart');
  }
  override canRun({ doc }: CommandContext): boolean {
    return selectedChart(doc)?.spec != null;
  }
  override run({ doc }: CommandContext, args: Record<string, unknown>): unknown {
    const chart = selectedChart(doc);
    if (!chart?.spec) throw new CommandError('Select one chart to edit.');
    return doc.transact(this.capability.labelEn, () => lib.setChartSpec!(chart, args.spec));
  }
}

// Layout edits act on the layout selected in Slide Master view, and elsewhere on
// the layout behind the current slide. Every slide on that layout sees the
// result, which is the point.
const layoutCommands = new Set([
  'setSlideLayoutName',
  'setSlideLayoutBackground',
  'clearSlideLayoutBackground',
  'setSlideLayoutPlaceholderBounds',
  'setSlideLayoutTitleIncluded',
  'setSlideLayoutFootersIncluded',
  'setSlideLayoutBackgroundGraphicsHidden',
  'addSlideLayoutPlaceholder',
  'removeSlideLayout',
]);

class LayoutCommand extends ManifestCommand {
  override get params(): ResolvedCapability['params'] {
    return super.params.filter((param) => param.name !== 'layout');
  }

  private layout(doc: CommandDoc): pptx.SlideLayoutData | null {
    if (doc.layoutTarget) {
      const { partName } = doc.layoutTarget;
      return partName === null ? null : pptx.findSlideLayoutByPartName(doc.pres, partName);
    }
    const slide = doc.slideAt(doc.selection.slideIndex);
    return slide ? pptx.getSlideLayout(slide) : null;
  }

  override canRun({ doc }: CommandContext): boolean {
    return this.layout(doc) !== null;
  }

  override run({ doc }: CommandContext, args: Record<string, unknown>): unknown {
    const layout = this.layout(doc);
    if (!layout) throw new CommandError('The slide is not bound to a layout.');
    const fn = lib[this.capability.id]!;
    const positional = this.params.map((param) => args[param.name]);
    return doc.transact(this.capability.labelEn, () => fn(layout, ...positional));
  }
}

// Master edits act on the master selected in Slide Master view (its own cell or
// one of its layouts), and elsewhere on the current slide's master.
const masterCommands = new Set([
  'setSlideMasterName',
  'setSlideMasterPreserved',
  'setSlideMasterPlaceholderIncluded',
  'removeSlideMaster',
  'addSlideLayout',
]);

class MasterCommand extends ManifestCommand {
  override get params(): ResolvedCapability['params'] {
    return super.params.filter((param) => param.name !== 'master');
  }

  private master(doc: CommandDoc): string | null {
    if (doc.layoutTarget) return doc.layoutTarget.master;
    const slide = doc.slideAt(doc.selection.slideIndex);
    return slide ? pptx.getSlideMasterPartName(slide) : null;
  }

  override canRun({ doc }: CommandContext): boolean {
    return this.master(doc) !== null;
  }

  override run({ doc }: CommandContext, args: Record<string, unknown>): unknown {
    const master = this.master(doc);
    if (!master) throw new CommandError('The slide has no slide master.');
    const fn = lib[this.capability.id]!;
    const positional = this.params.map((param) => args[param.name]);
    return doc.transact(this.capability.labelEn, () => fn(doc.pres, master, ...positional));
  }
}

class LockCommand extends ManifestCommand {
  override get params(): ResolvedCapability['params'] {
    return super.params.filter((param) => param.name !== 'shapes');
  }
  override canRun({ doc }: CommandContext): boolean {
    const shapes = selectedSiblingShapes(doc);
    return (
      shapes.length > 0 &&
      (this.capability.id !== 'setShapeAspectRatioLocked' ||
        shapes.every((shape) => !pptx.isShapeLocked(shape)))
    );
  }
  override run({ doc }: CommandContext, args: Record<string, unknown>): void {
    if (typeof args.locked !== 'boolean') throw new CommandError('locked must be a boolean.');
    const locked = args.locked;
    const shapes = selectedSiblingShapes(doc);
    if (!shapes.length) throw new CommandError('Select an object first.');
    if (this.capability.id === 'setShapeAspectRatioLocked') {
      doc.setDocumentSetting(() => pptx.setShapeAspectRatioLocked(shapes, locked));
    } else {
      doc.transact(this.capability.labelEn, () => pptx.setShapeLocked(shapes, locked));
    }
  }
}

const registry = new Map<string, Command>(
  capabilities.map((cap) => [
    cap.id,
    cap.id === 'setShapeLocked' || cap.id === 'setShapeAspectRatioLocked'
      ? new LockCommand(cap)
      : activeSlideCommands.has(cap.id) || cap.id === 'addBlankSlide' || cap.id === 'addSlide'
        ? new SlideCommand(cap)
        : layoutCommands.has(cap.id)
          ? new LayoutCommand(cap)
          : masterCommands.has(cap.id)
            ? new MasterCommand(cap)
            : cap.id === 'groupShapes' || cap.id === 'ungroupShapes'
              ? new GroupCommand(cap)
              : stackingCommands.has(cap.id)
                ? new StackingCommand(cap)
                : cap.id === 'setChartSpec'
                  ? new ChartCommand(cap)
                  : new ManifestCommand(cap),
  ]),
);

export function getCommand(id: string): Command | undefined {
  return registry.get(id);
}

export function allCommands(): readonly Command[] {
  return [...registry.values()];
}

/** Commands the current selection can run right now. */
export function runnableCommands(ctx: CommandContext): readonly Command[] {
  return allCommands().filter((c) => c.canRun(ctx));
}

export function hasCommand(id: string): boolean {
  return registry.has(id);
}

// Re-export so UI can introspect the manifest via the registry entry point.
export { capabilityById };
