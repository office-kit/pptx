<script lang="ts">
  // What the open master or layout is made of, shown while nothing on it is
  // selected. Objects on it (a logo, the slide number) are edited on the canvas
  // like objects on a slide.
  import {
    findSlideLayoutByPartName,
    getPresentationFonts,
    getPresentationTheme,
    getSlideBackground,
    getSlideLayoutName,
    getSlideLayoutPlaceholders,
    getSlideMasterName,
    getSlideMasterPlaceholders,
    getSlides,
    getSlideLayout,
    getSlideLayoutPartName,
    getSlideMasterPartName,
    getSlideShapes,
    getSlideSize,
    getShapeId,
    isSlideLayoutBackgroundGraphicsHidden,
    setPresentationFonts,
    setPresentationTheme,
    type LayoutPlaceholderKind,
    type PresentationTheme,
  } from '@office-kit/pptx';
  import { getEditor } from '../core/context.ts';
  import { THEMES } from '../core/design-presets.ts';
  import { t } from '../i18n/i18n.svelte.ts';
  import ColorPicker from '../ui/ColorPicker.svelte';

  const THEME_COLORS = [
    ['dark1', 'Text'], ['light1', 'Background'], ['dark2', 'Text 2'], ['light2', 'Background 2'],
    ['accent1', 'Accent 1'], ['accent2', 'Accent 2'], ['accent3', 'Accent 3'],
    ['accent4', 'Accent 4'], ['accent5', 'Accent 5'], ['accent6', 'Accent 6'],
    ['hyperlink', 'Hyperlink'], ['followedHyperlink', 'Followed Hyperlink'],
  ] as const satisfies ReadonlyArray<readonly [keyof PresentationTheme, string]>;
  const MASTER_PLACEHOLDERS = [
    ['title', 'Title'], ['body', 'Text'], ['dt', 'Date'], ['ftr', 'Footer'], ['sldNum', 'Slide number'],
  ] as const;

  const PLACEHOLDER_KINDS: ReadonlyArray<readonly [LayoutPlaceholderKind, string]> = [
    ['content', 'Content'], ['text', 'Text'], ['verticalText', 'Text (Vertical)'],
    ['picture', 'Picture'], ['chart', 'Chart'], ['table', 'Table'], ['media', 'Media'],
  ];
  /** A new placeholder's share of the slide, centered, to move and size on the canvas. */
  const PLACEHOLDER_SHARE = 0.4;

  const editor = getEditor();
  const doc = editor.doc;
  const master = $derived(doc.layoutTarget?.master ?? null);
  const layout = $derived.by(() => {
    doc.version;
    const part = doc.layoutTarget?.partName;
    return part ? findSlideLayoutByPartName(doc.pres, part) : null;
  });
  const name = $derived.by(() => { doc.version; return layout ? getSlideLayoutName(layout) : master ? (getSlideMasterName(doc.pres, master) ?? '') : ''; });
  const types = $derived.by(() => {
    doc.version;
    const list = layout ? getSlideLayoutPlaceholders(layout) : master ? getSlideMasterPlaceholders(doc.pres, master) : [];
    return new Set(list.map((item) => (item.type === 'ctrTitle' ? 'title' : item.type)));
  });
  const usedBy = $derived.by(() => {
    doc.version;
    return getSlides(doc.pres).filter((slide) => {
      const own = getSlideLayout(slide);
      if (!own) return false;
      return layout ? getSlideLayoutPartName(own) === getSlideLayoutPartName(layout) : getSlideMasterPartName(own) === master;
    }).length;
  });
  const background = $derived.by(() => { doc.version; return doc.templateSlide ? getSlideBackground(doc.templateSlide) : null; });
  const theme = $derived.by(() => { doc.version; return getPresentationTheme(doc.pres); });
  const fonts = $derived.by(() => { doc.version; return getPresentationFonts(doc.pres); });

  function rename(value: string) {
    if (value.trim() === '') return;
    if (layout) editor.invoke('setSlideLayoutName', { name: value });
    else editor.invoke('setSlideMasterName', { name: value });
  }
  function addPlaceholder(kind: string) {
    const size = getSlideSize(doc.pres);
    if (!size) return;
    const w = Math.round(size.width * PLACEHOLDER_SHARE);
    const h = Math.round(size.height * PLACEHOLDER_SHARE);
    const added = editor.invoke('addSlideLayoutPlaceholder', { kind, bounds: { x: Math.round((size.width - w) / 2), y: Math.round((size.height - h) / 2), w, h } });
    const shape = doc.templateSlide && getSlideShapes(doc.templateSlide).at(-1);
    if (added !== undefined && shape) doc.selectShape(doc.selection.slideIndex, getShapeId(shape));
  }
  function applyTheme(index: number) {
    const preset = THEMES[index];
    if (!preset) return;
    const { name: _name, ...input } = preset.fonts;
    doc.transact(t('Themes'), () => {
      setPresentationTheme(doc.pres, preset.colors);
      setPresentationFonts(doc.pres, input);
    });
  }
  const setColor = (key: keyof PresentationTheme, color: string) =>
    doc.transact(t('Theme Colors'), () => setPresentationTheme(doc.pres, { [key]: color }));
  const setFont = (key: 'majorLatin' | 'minorLatin' | 'majorEastAsian' | 'minorEastAsian', family: string) =>
    doc.transact(t('Theme Fonts'), () => setPresentationFonts(doc.pres, { [key]: family.trim() }));
</script>

<section aria-label={t(layout ? 'Layout' : 'Slide Master')}>
  <strong>{t(layout ? 'Layout' : 'Slide Master')}</strong>
  <span class="note">{t('Slides that follow this')}: {usedBy}</span>
  <label>{t('Name')}<input class="ok-input" value={name} onchange={(event) => rename(event.currentTarget.value)} /></label>
</section>

<section aria-label={t('Shown on slides')}>
  <strong>{t('Shown on slides')}</strong>
  {#if layout}
    <label class="check"><input type="checkbox" checked={types.has('title')} onchange={(event) => editor.invoke('setSlideLayoutTitleIncluded', { included: event.currentTarget.checked })} />{t('Title')}</label>
    <label class="check"><input type="checkbox" checked={types.has('dt') || types.has('ftr') || types.has('sldNum')} onchange={(event) => editor.invoke('setSlideLayoutFootersIncluded', { included: event.currentTarget.checked })} />{t('Date, footer and slide number')}</label>
    <label class="check"><input type="checkbox" checked={!isSlideLayoutBackgroundGraphicsHidden(layout)} onchange={(event) => editor.invoke('setSlideLayoutBackgroundGraphicsHidden', { hidden: !event.currentTarget.checked })} />{t('Logo and graphics of the master')}</label>
  {:else}
    {#each MASTER_PLACEHOLDERS as [type, label] (type)}
      <label class="check"><input type="checkbox" checked={types.has(type)} onchange={(event) => editor.invoke('setSlideMasterPlaceholderIncluded', { type, included: event.currentTarget.checked })} />{t(label)}</label>
    {/each}
  {/if}
  {#if layout}
    <label>{t('Add a placeholder')}
      <select class="ok-input" aria-label={t('Add a placeholder')} value="" onchange={(event) => { const kind = event.currentTarget.value; event.currentTarget.value = ''; addPlaceholder(kind); }}>
        <option value="" disabled>{t('Choose what it holds')}</option>
        {#each PLACEHOLDER_KINDS as [kind, label] (kind)}<option value={kind}>{t(label)}</option>{/each}
      </select>
    </label>
  {/if}
  <button class="ok-btn" onclick={() => (editor.activeDialog = 'headerFooter')}>{t('Header and Footer')}…</button>
</section>

<section aria-label={t('Background')}>
  <strong>{t('Background')}</strong>
  <div class="row"><span>{t('Background color')}</span><ColorPicker label={t('Background color')} value={background?.kind === 'solid' ? background.color : undefined} choose={(color) => editor.invoke('setSlideBackground', { color })} /></div>
  {#if layout}<button class="ok-btn" disabled={background?.kind === 'inherit'} onclick={() => editor.invoke('clearSlideBackground')}>{t('Reset background')}</button>{/if}
</section>

{#if theme}
  <section aria-label={t('Theme')}>
    <strong>{t('Theme')}</strong>
    <label>{t('Start from')}
      <select class="ok-input" aria-label={t('Start from')} value="" onchange={(event) => { applyTheme(Number(event.currentTarget.value)); event.currentTarget.value = ''; }}>
        <option value="" disabled>{t('Choose a theme')}</option>
        {#each THEMES as preset, i (preset.name)}<option value={i}>{t(preset.name)}</option>{/each}
      </select>
    </label>
    {#each THEME_COLORS as [key, label] (key)}
      <div class="row"><span>{t(label)}</span><ColorPicker label={t(label)} value={theme[key]} choose={(color) => setColor(key, color)} /></div>
    {/each}
    <label>{t('Heading font')}<input class="ok-input" value={fonts?.majorLatin ?? ''} onchange={(event) => setFont('majorLatin', event.currentTarget.value)} /></label>
    <label>{t('Body font')}<input class="ok-input" value={fonts?.minorLatin ?? ''} onchange={(event) => setFont('minorLatin', event.currentTarget.value)} /></label>
    <label>{t('Heading font (Japanese)')}<input class="ok-input" value={fonts?.majorEastAsian ?? ''} onchange={(event) => setFont('majorEastAsian', event.currentTarget.value)} /></label>
    <label>{t('Body font (Japanese)')}<input class="ok-input" value={fonts?.minorEastAsian ?? ''} onchange={(event) => setFont('minorEastAsian', event.currentTarget.value)} /></label>
  </section>
{/if}

<style>
  section { display: grid; gap: 10px; padding: 12px; border-bottom: 1px solid var(--ok-border); }
  strong { font-size: 12px; }
  .note { font-size: 11px; color: var(--ok-muted); }
  label { display: grid; gap: 6px; font-size: 11px; }
  .check { display: flex; align-items: center; gap: 6px; }
  .check input { margin: 0; accent-color: var(--ok-accent); }
  .row { display: flex; align-items: center; justify-content: space-between; font-size: 11px; }
</style>
