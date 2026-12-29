<script lang="ts">
  // The commands people reach for with something selected, right above it. It
  // shows only what applies: characters for text, paint for shapes, replace and
  // crop for pictures, data for charts. Everything else stays one step away in
  // the format panel and the context menu.
  import { getShapeChartSpec, getShapeFillEffective, getShapeKind, getShapeStrokeEffective, isShapeTextBox, isTableShape, setParagraphBullet, type Color } from '@office-kit/pptx';
  import { getEditor } from '../core/context.ts';
  import { alignParagraphs, canAlignParagraphs, paragraphAlignment } from '../core/paragraph-alignment.ts';
  import { editTargetParagraphs, targetParagraphProperties } from '../core/paragraph-targets.ts';
  import { textFormatActive } from '../core/text-format-toggle.ts';
  import { textTarget } from '../core/text-target.svelte.ts';
  import { t } from '../i18n/i18n.svelte.ts';
  import ColorPicker from '../ui/ColorPicker.svelte';
  import FontFamilyInput from '../ui/FontFamilyInput.svelte';
  import FontSizeInput from '../ui/FontSizeInput.svelte';
  import Icon from '../ui/Icon.svelte';

  /** The selection on screen, in the coordinates of the toolbar's container. */
  let { target, container, inset = 0 }: {
    target: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number };
    container: { readonly width: number; readonly height: number };
    /** What the rulers cover along the container's top and left edges. */
    inset?: number;
  } = $props();
  const editor = getEditor();
  const doc = editor.doc;
  const text = textTarget(editor);

  // Clears the rotation handle, which stands 24 px above the selection.
  const GAP = 34;
  const EDGE = 8;
  let width = $state(0);
  let height = $state(0);
  const left = $derived(Math.max(EDGE + inset, Math.min((target.left + target.right - width) / 2, container.width - width - EDGE)));
  const top = $derived.by(() => {
    const above = target.top - GAP - height;
    if (above >= EDGE + inset) return above;
    const below = target.bottom + EDGE + 6;
    // A selection as tall as the view leaves no room outside it.
    return below + height <= container.height - EDGE ? below : EDGE + inset;
  });

  const shapes = $derived.by(() => { doc.version; return editor.selectedShapes(); });
  const kinds = $derived.by(() => {
    const single = shapes.length === 1 ? shapes[0]! : null;
    const all = (test: (shape: (typeof shapes)[number]) => boolean) => shapes.length > 0 && shapes.every(test);
    return {
      cell: doc.selection.kind === 'cell',
      picture: single !== null && getShapeKind(single) === 'picture',
      chart: single !== null && getShapeChartSpec(single) !== null,
      table: single !== null && isTableShape(single),
      fillable: all((shape) => getShapeKind(shape) === 'shape' && !isShapeTextBox(shape)),
      outlined: all((shape) => ['shape', 'connector'].includes(getShapeKind(shape)) && !isShapeTextBox(shape)),
    };
  });
  const hasText = $derived(text.enabled && (kinds.cell || !kinds.table));
  const locked = $derived(editor.selectionLocked());

  const same = <T,>(values: readonly T[]): T | undefined => (values.length && values.every((value) => value === values[0]) ? values[0] : undefined);
  const font = $derived(same(text.formats.map((format) => format.font)));
  const size = $derived(same(text.formats.map((format) => format.size)));
  const color = $derived(same(text.formats.map((format) => format.color)) ?? undefined);
  const shownColor = $derived(same((text.displayFormats ?? []).map((format) => format.color)) ?? undefined);
  const fillColor = $derived.by(() => {
    doc.version;
    return same(shapes.map((shape) => { const fill = getShapeFillEffective(doc.pres, shape); return fill.kind === 'solid' ? fill.color : undefined; }));
  });
  const strokeColor = $derived.by(() => { doc.version; return same(shapes.map((shape) => { const line = getShapeStrokeEffective(doc.pres, shape); return line && 'color' in line ? line.color : undefined; })); });

  const ALIGNMENTS = ['left', 'center', 'right'] as const;
  const alignment = $derived(paragraphAlignment(editor));
  const nextAlignment = $derived(ALIGNMENTS[(ALIGNMENTS.indexOf(alignment as (typeof ALIGNMENTS)[number]) + 1) % ALIGNMENTS.length]!);
  const bulleted = $derived.by(() => {
    doc.version;
    const paragraphs = targetParagraphProperties(editor);
    return paragraphs.length > 0 && paragraphs.every(({ bullet }) => bullet === 'bullet' || (typeof bullet === 'object' && bullet !== null && 'char' in bullet));
  });
  const keepFocus = (event: MouseEvent) => event.preventDefault();
  const fill = (value: Color) => editor.invoke('setShapeFill', { color: { color: value } });
  const stroke = (value: Color) => editor.invoke('setShapeStroke', { options: { color: value } });
  function more(event: MouseEvent) {
    const box = (event.currentTarget as HTMLElement).getBoundingClientRect();
    editor.openContextMenu(box.left, box.bottom + 6);
  }
</script>

{#snippet action(label: string, icon: string, run: (event: MouseEvent) => void, options: { pressed?: boolean; disabled?: boolean } = {})}
  <button class="tool" aria-label={t(label)} title={t(label)} aria-pressed={options.pressed} disabled={options.disabled} onmousedown={keepFocus} onclick={run}><Icon name={icon} size={18} /></button>
{/snippet}

<div
  class="selection-toolbar"
  role="toolbar"
  tabindex="-1"
  aria-label={t('Selection')}
  style:left="{left}px"
  style:top="{top}px"
  style:visibility={width ? 'visible' : 'hidden'}
  bind:offsetWidth={width}
  bind:offsetHeight={height}
  onpointerdown={(event) => event.stopPropagation()}
>
  {#if kinds.picture}
    <button class="tool wide" disabled={locked || !editor.canRun('setShapeImage')} onclick={() => editor.openDialog('setShapeImage')}><Icon name="replace" size={18} />{t('Replace')}</button>
    {@render action('Crop', 'crop', () => editor.openDialog('setShapeImageCrop'), { disabled: !editor.canRun('setShapeImageCrop') })}
    {@render action('Alt Text', 'alt-text', () => (editor.activeDialog = 'altText'), { disabled: !editor.canRun('setShapeDescription') })}
    <span class="sep"></span>
  {:else if kinds.chart}
    <button class="tool wide" disabled={!editor.canRun('setChartSpec')} onclick={() => editor.openDialog('setChartSpec')}><Icon name="chart" size={18} />{t('Edit Data')}</button>
    <span class="sep"></span>
  {/if}
  {#if kinds.outlined}
    {#if kinds.fillable}
      <span class="color-slot"><ColorPicker compact dot label={t('Shape Fill')} value={fillColor} resolvedColor={fillColor} choose={fill} /></span>
    {/if}
    <span class="color-slot"><ColorPicker compact dot="ring" label={t('Shape Outline')} value={strokeColor} resolvedColor={strokeColor} choose={stroke} /></span>
    <span class="sep"></span>
  {/if}
  {#if hasText}
    <div class="font"><FontFamilyInput label={t('Font')} families={text.themeFonts} value={font} choose={(value) => text.apply({ font: value, fontEastAsian: value, fontComplexScript: value })} /></div>
    <FontSizeInput value={size} choose={(value) => text.apply({ size: value })} />
    <span class="sep"></span>
    {#each [['bold', 'Bold', 'B'], ['italic', 'Italic', 'I'], ['underline', 'Underline', 'U']] as const as [property, label, letter] (property)}
      <button class="tool letter {property}" aria-label={t(label)} title={t(label)} aria-pressed={textFormatActive(text.formats, property)} onmousedown={keepFocus} onclick={() => text.toggle(property)}>{letter}</button>
    {/each}
    <span class="color-slot"><ColorPicker compact glyph="A" label={t('Text color')} value={color} resolvedColor={shownColor} choose={(value) => text.apply({ color: value })} /></span>
    {#if canAlignParagraphs(editor) || kinds.cell}
      <span class="sep"></span>
      {#if canAlignParagraphs(editor)}
        <button class="tool" aria-label={`${t('Paragraph alignment')}: ${t(nextAlignment === 'left' ? 'Align Left' : nextAlignment === 'center' ? 'Center' : 'Align Right')}`} title={t('Paragraph alignment')} onmousedown={keepFocus} onclick={() => alignParagraphs(editor, nextAlignment)}>
          <svg width="18" height="18" viewBox="0 0 24 24" aria-hidden="true"><path d={alignment === 'center' ? 'M4 6h16M7 11h10M4 16h16' : alignment === 'right' ? 'M4 6h16M10 11h10M4 16h16' : 'M4 6h16M4 11h10M4 16h16'} /></svg>
        </button>
      {/if}
      {@render action('Bullets', 'bullets', () => editTargetParagraphs(editor, (shape, index) => setParagraphBullet(shape, index, bulleted ? 'none' : 'bullet')), { pressed: bulleted })}
    {/if}
    <span class="sep"></span>
  {/if}
  {#if !editor.inlineTextFormat && !kinds.cell}
    {@render action('Duplicate', 'duplicate', () => editor.duplicateSelection())}
    {@render action('Delete', 'trash', () => editor.deleteSelection(), { disabled: locked })}
  {/if}
  {@render action('More', 'more', more)}
</div>

<style>
  .selection-toolbar { position: absolute; z-index: 30; display: flex; align-items: center; gap: 2px; padding: 4px; border: 1px solid var(--ok-border); border-radius: 12px; background: var(--ok-panel); box-shadow: var(--ok-shadow-lg); white-space: nowrap; animation: appear 0.12s ease-out; }
  @keyframes appear { from { opacity: 0; } }
  @media (prefers-reduced-motion: reduce) { .selection-toolbar { animation: none; } }
  .tool { display: grid; place-items: center; min-width: 30px; height: 30px; padding: 0 6px; border: 0; border-radius: 8px; background: none; color: var(--ok-text); font: inherit; cursor: pointer; }
  .tool.wide { display: flex; align-items: center; gap: 6px; padding: 0 10px 0 8px; }
  .tool:hover:not(:disabled), .color-slot:hover { background: var(--ok-hover); }
  .tool:disabled { opacity: 0.4; cursor: default; }
  .tool:focus-visible { outline: 2px solid var(--ok-accent); outline-offset: -2px; }
  .tool[aria-pressed='true'] { background: var(--ok-selected); color: var(--ok-accent); }
  .tool svg { fill: none; stroke: currentColor; stroke-width: 1.8; stroke-linecap: round; }
  .letter { font-size: 14px; }
  .bold { font-weight: 700; }
  .italic { font-family: Georgia, serif; font-style: italic; }
  .underline { text-decoration: underline; text-underline-offset: 2px; }
  .color-slot { display: grid; place-items: center; min-width: 32px; height: 30px; border-radius: 8px; }
  .sep { width: 1px; height: 18px; margin: 0 4px; background: var(--ok-border); }
  .selection-toolbar :global(.font-field input), .selection-toolbar :global(.size-field input) { height: 28px; border-color: transparent; border-radius: 8px 0 0 8px; background: transparent; }
  .selection-toolbar :global(.font-field input) { width: 116px; text-overflow: ellipsis; }
  .selection-toolbar :global(.font-field button), .selection-toolbar :global(.size-field button) { height: 28px; border-color: transparent; border-radius: 0 8px 8px 0; background: transparent; color: var(--ok-text-3); }
  .selection-toolbar :global(.font-field:hover), .selection-toolbar :global(.size-field:hover) { border-radius: 8px; background: var(--ok-hover); }
</style>
