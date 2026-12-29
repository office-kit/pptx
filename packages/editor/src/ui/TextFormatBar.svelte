<script lang="ts">
  import { asColor, type TextFormat } from '@office-kit/pptx';
  import { textFormatActive, toggleTextFormat, type TextFormatToggle } from '../core/text-format-toggle.ts';
  import ColorPicker from './ColorPicker.svelte';
  import FontFamilyInput from './FontFamilyInput.svelte';
  import { t } from '../i18n/i18n.svelte.ts';

  let { formats, selected, onformat, onlink, context }: {
    formats: TextFormat[];
    selected: boolean;
    onformat: (format: TextFormat, reset?: boolean) => void;
    onlink?: () => void;
    context: 'cells' | 'objects';
  } = $props();
  function toggle(property: TextFormatToggle) {
    onformat(toggleTextFormat(formats, property));
  }
  const fontChoices = $derived([...new Set([...formats.flatMap((format) => [format.font, format.fontEastAsian, format.fontComplexScript].filter((family): family is string => !!family))])]);
  const font = $derived(formats.length && formats.every((f) => f.font === formats[0]?.font) ? formats[0]?.font ?? '' : '');
  const size = $derived(formats.length && formats.every((f) => f.size === formats[0]?.size) ? formats[0]?.size : undefined);
  const highlight = $derived(formats.length && formats.every(f => f.highlight === formats[0]?.highlight) && /^#[0-9a-f]{6}$/i.test(formats[0]?.highlight ?? '') ? formats[0]!.highlight! : null);
  const color = $derived(formats.length && formats.every((f) => f.color === formats[0]?.color) ? formats[0]?.color : undefined);
</script>

<div class="text-format-bar" role="group" aria-label={t(context === 'cells' ? 'Format selected cells' : 'Format selected objects')}>
  <span>{t(context === 'cells' ? 'Formatting applies to all selected cells' : 'Formatting applies to all text in selected objects')}</span>
  <div class="font-controls">
  <div class="font-fields">
  <label><span>{t('Font')}</span><FontFamilyInput families={fontChoices} value={font} disabled={!selected} choose={font => onformat({font, fontEastAsian: font, fontComplexScript: font})} /></label>
  <label><span>{t('Font size')}</span><input class="ok-input size" aria-label={t('Font size')} type="number" min="1" max="4000" step="0.5" disabled={!selected} value={size ?? ''} placeholder="—" onchange={(e) => { if (e.currentTarget.value && e.currentTarget.reportValidity()) onformat({size:e.currentTarget.valueAsNumber}); }} /></label>
  <button class="ok-btn clear-format" aria-label={t('Clear text formatting')} title={t('Clear text formatting')} disabled={!selected} onmousedown={e => e.preventDefault()} onclick={() => onformat({}, true)}>{t('Clear text formatting')}</button>
  </div>
  <div class="font-buttons">
  {#each [
    { property: 'bold', label: 'Bold' },
    { property: 'italic', label: 'Italic' },
    { property: 'underline', label: 'Underline' },
    { property: 'strike', label: 'Strikethrough' },
    { property: 'superscript', label: 'Superscript' },
    { property: 'subscript', label: 'Subscript' },
  ] as const as item}
    <button class="ok-btn" aria-label={t(item.label)} title={t(item.label)} aria-pressed={textFormatActive(formats, item.property)} disabled={!selected} onmousedown={e => e.preventDefault()} onclick={() => toggle(item.property)}>
      {#if item.property === 'bold'}<b>B</b>{:else if item.property === 'italic'}<i>I</i>{:else if item.property === 'underline'}<u>U</u>{:else if item.property === 'strike'}<s>S</s>{:else if item.property === 'superscript'}x<sup>2</sup>{:else}x<sub>2</sub>{/if}
    </button>
  {/each}
  <div class="color-field"><span>{t('Text color')}</span><ColorPicker label={t('Text color')} value={color ?? undefined} disabled={!selected} choose={color => onformat({ color })} /></div>
  <label><span>{t('Highlight color')}</span><input aria-label={t('Highlight color')} type="color" value={highlight ?? '#ffff00'} title={highlight ?? t('Mixed or inherited')} disabled={!selected} onchange={e => { const picked = asColor(e.currentTarget.value); if (picked) onformat({ highlight: picked }); }} /></label>
  <button class="ok-btn" disabled={!selected} onmousedown={e => e.preventDefault()} onclick={() => onformat({ highlight: highlight ?? '#FFFF00' })}>{t('Apply highlight')}</button>
  <button class="ok-btn" disabled={!selected} onmousedown={e => e.preventDefault()} onclick={() => onformat({ highlight: null })}>{t('Remove highlight')}</button>
  </div>
  </div>
  {#if onlink}<button class="ok-btn" disabled={!selected} onmousedown={(e) => e.preventDefault()} onclick={onlink}>{t('Edit link')}</button>{/if}
</div>

<style>
  .text-format-bar { display: flex; flex-wrap: wrap; align-items: end; gap: 5px; padding: 6px 8px; background: var(--ok-panel); border-bottom: 1px solid var(--ok-border); }
  span { font-size: 11px; align-self: center; }
  label, .color-field { display: grid; gap: 2px; font-size: 10px; }
  .size { width: 56px; }
  input[type='color'] { width: 30px; height: 26px; padding: 0; border: 1px solid var(--ok-border); }
  button[aria-pressed='true'] { background: var(--ok-accent); color: white; }
  .font-controls, .font-fields, .font-buttons { display: contents; }
</style>
