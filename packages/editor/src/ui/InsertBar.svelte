<script lang="ts">
  // What goes on a slide, one click away. Text and pictures land on the slide at
  // once, ready to type in or move; a shape is drawn where the pointer drags.
  import { tick } from 'svelte';
  import { getEditor } from '../core/context.ts';
  import { eventTarget } from '../core/dom-root.ts';
  import { insertMedia, insertScreenshot, insertTable, insertTextBox, pickFile } from '../core/insert-objects.ts';
  import { t } from '../i18n/i18n.svelte.ts';
  import Icon from './Icon.svelte';

  const editor = getEditor();
  const doc = editor.doc;
  const GRID = { rows: 8, columns: 8 };

  let root: HTMLElement;
  let open = $state<'table' | 'more' | null>(null);
  let hover = $state({ rows: 3, columns: 3 });
  const disabled = $derived(!doc.currentSlide);

  async function toggle(menu: 'table' | 'more') {
    open = open === menu ? null : menu;
    if (!open) return;
    hover = { rows: 3, columns: 3 };
    await tick();
    root.querySelector<HTMLElement>('.popover button:not(:disabled)')?.focus();
  }
  function run(action: () => void) {
    open = null;
    action();
  }
  async function text() {
    insertTextBox(editor, t('Text Box'), t('Text'), false);
    await tick();
    editor.editSelectedText(true);
  }
  async function image() {
    const file = await pickFile('image/*');
    if (!file) return;
    const url = URL.createObjectURL(file);
    try {
      const picture = new Image();
      picture.src = url;
      await picture.decode();
      editor.applyImage(new Uint8Array(await file.arrayBuffer()), file.name, picture.naturalWidth, picture.naturalHeight);
    } catch {
      editor.toast('error', t('The image could not be read'));
    } finally {
      URL.revokeObjectURL(url);
    }
  }
  function table(rows: number, columns: number) {
    run(() => insertTable(editor, t('Insert table'), rows, columns, { header: true, banded: true }));
  }
  function gridKeys(event: KeyboardEvent) {
    const step: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    const move = step[event.key];
    if (!move) return;
    event.preventDefault();
    event.stopPropagation();
    hover = {
      rows: Math.max(1, Math.min(GRID.rows, hover.rows + move[0])),
      columns: Math.max(1, Math.min(GRID.columns, hover.columns + move[1])),
    };
  }
  function menuKeys(event: KeyboardEvent) {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
    event.preventDefault();
    event.stopPropagation();
    const items = [...root.querySelectorAll<HTMLButtonElement>('.popover button:not(:disabled)')];
    const index = items.indexOf(event.target as HTMLButtonElement);
    items[(index + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length]?.focus();
  }

  interface Tool {
    readonly id: string;
    readonly label: string;
    readonly icon: string;
    readonly menu?: 'table' | 'more';
    readonly run?: (button: HTMLElement) => void;
  }
  const TOOLS: readonly Tool[] = [
    { id: 'text', label: 'Text', icon: 'text-run', run: () => void text() },
    { id: 'shapes', label: 'Shapes', icon: 'shapes', run: (button) => editor.openShapeGallery(button) },
    { id: 'image', label: 'Image', icon: 'image', run: () => void image() },
    { id: 'chart', label: 'Chart', icon: 'chart', run: () => editor.runOrPrompt('addSlideChart') },
    { id: 'table', label: 'Table', icon: 'table', menu: 'table' },
    { id: 'more', label: 'More', icon: 'more', menu: 'more' },
  ];
  const MORE: readonly { readonly label: string; readonly icon: string; readonly run: () => void }[] = [
    { label: 'Text Art', icon: 'text-art', run: () => { const button = root.querySelector<HTMLElement>('[data-tool="more"]'); if (button) editor.openTextArtGallery(button); } },
    { label: 'Video', icon: 'video', run: () => void insertMedia(editor, 'video', t('Video')) },
    { label: 'Audio', icon: 'audio', run: () => void insertMedia(editor, 'audio', t('Audio')) },
    { label: 'Screenshot', icon: 'screenshot', run: () => void insertScreenshot(editor, t('Screenshot')) },
    { label: 'Comment', icon: 'comment', run: () => editor.runOrPrompt('addSlideComment') },
  ];
</script>

<svelte:window
  onpointerdown={(event) => { if (open && !(eventTarget(event) as Element).closest?.('.insert-bar')) open = null; }}
  onkeydown={(event) => {
    if (event.key !== 'Escape' || !open) return;
    event.preventDefault();
    const trigger = root.querySelector<HTMLElement>(`[data-tool="${open}"]`);
    open = null;
    trigger?.focus();
  }}
/>

<div class="insert-bar" role="toolbar" aria-label={t('Insert')} bind:this={root}>
  {#each TOOLS as tool (tool.id)}
    <div class="anchor">
      <button
        class="tool"
        data-tool={tool.id}
        aria-label={t(tool.label)}
        title={t(tool.label)}
        aria-haspopup={tool.menu || tool.id === 'shapes' ? 'menu' : undefined}
        aria-expanded={tool.menu ? open === tool.menu : tool.id === 'shapes' ? editor.shapeGallery !== null : undefined}
        {disabled}
        onclick={(event) => (tool.menu ? void toggle(tool.menu) : tool.run?.(event.currentTarget))}
      ><Icon name={tool.icon} size={20} /><span>{t(tool.label)}</span></button>
      {#if tool.menu === 'table' && open === 'table'}
        <div class="popover table" role="dialog" aria-label={t('Insert table')}>
          <!-- One stop in the tab order: arrows size the table, Enter inserts it. -->
          <button class="grid" style:--columns={GRID.columns} aria-label={`${hover.columns} × ${hover.rows}`} onkeydown={gridKeys} onclick={() => table(hover.rows, hover.columns)}>
            {#each { length: GRID.rows * GRID.columns }, index}
              {@const row = Math.floor(index / GRID.columns) + 1}
              {@const column = (index % GRID.columns) + 1}
              <span class="cell" class:on={row <= hover.rows && column <= hover.columns} role="presentation" onpointerenter={() => (hover = { rows: row, columns: column })}></span>
            {/each}
          </button>
          <span class="size" aria-live="polite">{hover.columns} × {hover.rows}</span>
        </div>
      {:else if tool.menu === 'more' && open === 'more'}
        <div class="popover" role="menu" tabindex="-1" aria-label={t('More')} onkeydown={menuKeys}>
          {#each MORE as item (item.label)}
            <button class="item" role="menuitem" onclick={() => run(item.run)}><Icon name={item.icon} size={18} />{t(item.label)}</button>
          {/each}
        </div>
      {/if}
    </div>
  {/each}
</div>

<style>
  .insert-bar { display: flex; align-items: center; gap: 2px; }
  .anchor { position: relative; }
  .tool { display: flex; flex-direction: column; align-items: center; gap: 1px; min-width: 54px; padding: 4px 6px 3px; border: 0; border-radius: 8px; background: none; color: var(--ok-text-2); font: inherit; font-size: 11px; line-height: 14px; white-space: nowrap; cursor: pointer; transition: background 0.12s, color 0.12s; }
  .tool:hover:not(:disabled), .tool[aria-expanded='true'] { background: var(--ok-hover); color: var(--ok-text); }
  .tool:focus-visible, .item:focus-visible, .grid:focus-visible { outline: 2px solid var(--ok-accent); outline-offset: -1px; }
  .tool:disabled { opacity: 0.4; cursor: default; }
  @container topbar (max-width: 980px) {
    .tool { min-width: 34px; height: 34px; justify-content: center; }
    .tool span { display: none; }
  }
  .popover { position: absolute; top: calc(100% + 8px); left: 50%; z-index: 460; display: flex; flex-direction: column; min-width: 184px; padding: 6px; border: 1px solid var(--ok-border); border-radius: 12px; background: var(--ok-panel); box-shadow: var(--ok-shadow-lg); translate: -50% 0; }
  .item { display: flex; align-items: center; gap: 10px; padding: 7px 10px; border: 0; border-radius: 7px; background: none; color: var(--ok-text); font: inherit; text-align: left; cursor: pointer; }
  .item:hover { background: var(--ok-hover); }
  .table { align-items: center; min-width: 0; padding: 10px; }
  .grid { display: grid; grid-template-columns: repeat(var(--columns), 18px); gap: 0; padding: 0; border: 0; border-radius: 6px; background: none; cursor: pointer; }
  .cell { width: 14px; height: 14px; margin: 2px; border: 1px solid var(--ok-border-strong); border-radius: 3px; }
  .cell.on { border-color: var(--ok-accent); background: var(--ok-selected); }
  .size { margin-top: 6px; font-size: 12px; color: var(--ok-text-2); font-variant-numeric: tabular-nums; }
</style>
