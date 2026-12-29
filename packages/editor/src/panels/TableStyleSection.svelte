<script lang="ts">
  // How the whole table looks: a built-in style, and which of its rows and
  // columns stand out.
  import { BUILTIN_TABLE_STYLES, clearTableCellFill, getTableCells, getTableStyleFlags, getTableStyleId, setTableCellBorders, setTableStyleFlags, setTableStyleId, type SlideShapeData } from '@office-kit/pptx';
  import { getEditor } from '../core/context.ts';
  import { NO_STYLE_NO_GRID, tableStyleName, tableStyleSwatches } from '../core/table-styles.ts';
  import { getLocale, t } from '../i18n/i18n.svelte.ts';
  import TableStyleGallery from '../ui/TableStyleGallery.svelte';

  let { table }: { table: SlideShapeData } = $props();
  const OPTIONS = [
    ['firstRow', 'Header Row'], ['lastRow', 'Total Row'], ['bandRow', 'Banded Rows'],
    ['firstCol', 'First Column'], ['lastCol', 'Last Column'], ['bandCol', 'Banded Columns'],
  ] as const;
  const editor = getEditor();
  const doc = editor.doc;
  const locked = $derived(editor.selectionLocked());
  const flags = $derived.by(() => { doc.version; return getTableStyleFlags(table); });
  const current = $derived.by(() => { doc.version; return getTableStyleId(table)?.toUpperCase() ?? null; });
  const style = $derived(BUILTIN_TABLE_STYLES.find((item) => item.id === current));
  let open = $state(false);
  let button = $state<HTMLButtonElement>();
  const images = $derived(open && doc.currentSlide ? tableStyleSwatches(doc.currentSlide, doc.version, flags, BUILTIN_TABLE_STYLES.map((item) => item.id)) : new Map<string, string>());

  function close() {
    open = false;
    button?.focus();
  }
  function choose(id: string) {
    close();
    doc.transact(t('Table Styles'), () => setTableStyleId(table, id));
  }
  // The cells' own fills and borders would otherwise cover the cleared style.
  function clear() {
    close();
    doc.transact(t('Clear Table'), () => {
      setTableStyleId(table, NO_STYLE_NO_GRID);
      for (const cell of getTableCells(table).flat()) {
        clearTableCellFill(cell);
        setTableCellBorders(cell, null);
      }
    });
  }
</script>

<div class="style-field">
  <span>{t('Table style')}</span>
  <button class="ok-btn" bind:this={button} aria-label={t('Table style')} aria-haspopup="menu" aria-expanded={open} disabled={locked} onclick={() => (open = !open)}>{style ? tableStyleName(style.name, getLocale()) : t('Choose a style')} ▾</button>
</div>
{#if open && button}<TableStyleGallery {images} {current} {choose} {clear} {close} anchor={button} />{/if}
<div class="options">
  {#each OPTIONS as [key, label] (key)}
    <label><input type="checkbox" checked={flags[key] ?? false} disabled={locked} onchange={(event) => { const on = event.currentTarget.checked; doc.transact(t('Table Style Options'), () => setTableStyleFlags(table, { [key]: on })); }} />{t(label)}</label>
  {/each}
</div>

<style>
  .style-field { display: grid; gap: 4px; font-size: 11px; }
  .options { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; }
  label { display: flex; align-items: center; gap: 6px; font-size: 11px; }
  input { margin: 0; accent-color: var(--ok-accent); }
</style>
