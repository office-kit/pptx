<script module lang="ts">
  let instances = 0;
</script>

<script lang="ts">
  import MenuBar from './MenuBar.svelte';
  import { getEditor } from '../core/context.ts';
  import { downloadPptx } from '../core/download.ts';
  import { t } from '../i18n/i18n.svelte.ts';
  import type { Attachment } from 'svelte/attachments';
  import AgentsButton from './AgentsButton.svelte';
  import Icon from './Icon.svelte';
  import InsertBar from './InsertBar.svelte';
  import ProposalBar from './ProposalBar.svelte';

  let { onsave, autoSave = false, compact = false, status }: { onsave?: () => Promise<void>; autoSave?: boolean; compact?: boolean; status?: HTMLElement } = $props();
  // `$props.id()` would leave a global on the host page.
  const uid = `ok-topbar-${++instances}`;
  const editor = getEditor();
  const doc = editor.doc;
  // One row carries the whole interface: the deck on the left, what to add in the
  // middle, and what to do with the deck on the right.
  let fileInput = $state<HTMLInputElement>();
  const commentsOpen = $derived(editor.activeDialog === 'addSlideComment');
  function toggleComments() {
    if (commentsOpen) editor.activeDialog = null;
    else editor.openDialog('addSlideComment');
  }
  function toggleFormat() {
    if (editor.propertiesPaneVisible) editor.propertiesPaneVisible = false;
    else if (editor.selectedShapes().length || doc.selection.kind === 'cell') editor.showShapeFormat();
    else editor.showBackgroundFormat();
  }

  async function onOpen(e: Event) {
    const input = e.currentTarget as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      await doc.loadBytes(buf, file.name);
      if (onsave) doc.dirty = true;
      editor.toast('info', `${t('Opened')} ${file.name}`);
    } catch (err) {
      editor.toast('error', `${t('Open failed')}: ${(err as Error).message}`);
    }
    input.value = '';
  }

  function newPresentation() {
    doc.resetBlank();
    if (onsave) doc.dirty = true;
  }

  // The host's element stays in the host's DOM: inside a shadow root it is
  // slotted, so the page's own styles still reach it.
  const STATUS_SLOT = 'office-kit-status';
  function hostStatus(element: HTMLElement): Attachment<HTMLElement> {
    return (container) => {
      const root = container.getRootNode();
      if (root instanceof ShadowRoot) {
        const slot = document.createElement('slot');
        slot.name = STATUS_SLOT;
        container.append(slot);
        element.slot = STATUS_SLOT;
        root.host.append(element);
      } else {
        container.append(element);
      }
      return () => element.remove();
    };
  }

  async function onSave() {
    try {
      const version = await downloadPptx(doc);
      if (!onsave) doc.markSaved(version);
      editor.toast('info', t('Saved .pptx'));
    } catch (err) {
      editor.toast('error', `${t('Save failed')}: ${(err as Error).message}`);
    }
  }
</script>

<div class="topbar" class:compact>
  <MenuBar file={{ save: () => void (onsave ?? onSave)(), download: () => void onSave(), open: () => fileInput?.click(), newPresentation }} />

  <div class="deck">
    <span class="deck-name" title={doc.fileName}>{doc.fileName.replace(/\.pptx$/i, '')}</span>
    {#if status}<div class="deck-state" {@attach hostStatus(status)}></div>
    {:else}<span class="deck-state">{t(doc.dirty ? 'Unsaved changes' : 'Saved')}</span>{/if}
  </div>
  <div class="cluster">
    <button class="tool" title={t('Undo (Ctrl+Z)')} aria-label={t('Undo')} aria-describedby="{uid}-undo" disabled={!doc.canUndo} onclick={() => doc.undo()}><Icon name="undo" size={18} /></button>
    <button class="tool" title={t('Redo (Ctrl+Y)')} aria-label={t('Redo')} aria-describedby="{uid}-redo" disabled={!doc.canRedo} onclick={() => doc.redo()}><Icon name="redo" size={18} /></button>
    <!-- Which edit each button takes back or restores, such as an agent's. -->
    <span id="{uid}-undo" hidden>{doc.undoLabel}</span>
    <span id="{uid}-redo" hidden>{doc.redoLabel}</span>
  </div>
  <div class="middle"><InsertBar /></div>
  <div class="cluster end">
    <button class="tool" title={t('Find and replace')} aria-label={t('Find and replace')} disabled={!doc.currentSlide} onclick={() => editor.openDialog('replaceTextInPresentation')}><Icon name="search" size={18} /></button>
    <button class="tool" title={t('Comments')} aria-label={t('Comments')} aria-pressed={commentsOpen} disabled={!doc.currentSlide} onclick={toggleComments}><Icon name="comment" size={18} /></button>
    <button class="tool" title={t('Format')} aria-label={t('Format')} aria-pressed={editor.propertiesPaneVisible} onclick={toggleFormat}><Icon name="panel" size={18} /></button>
    <AgentsButton />
    {#if autoSave}
      <label class="autosave"><span>{t('AutoSave')}</span><input type="checkbox" role="switch" bind:checked={editor.autoSave} /></label>
    {/if}
    {#if editor.viewMode === 'slideMaster'}<button class="wide" onclick={() => editor.setViewMode('normal')}>{t('Back to slides')}</button>{/if}
    {#if editor.canPresent}<button class="wide" onclick={() => editor.present('current')}><Icon name="play" size={18} />{t('Present')}</button>{/if}
    <button class="wide primary" title={t('Save as .pptx')} onclick={onsave ?? onSave}>{t(onsave ? 'Save' : 'Download')}</button>
  </div>
  {#if editor.proposal}<ProposalBar proposal={editor.proposal} />{/if}

  <input
    bind:this={fileInput}
    type="file"
    accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
    style="display:none"
    onchange={onOpen}
  />
</div>

<style>
  .topbar {
    container: topbar / inline-size;
    display: grid;
    grid-template-columns: auto minmax(0, auto) auto minmax(0, 1fr) auto auto;
    align-items: center;
    gap: 8px;
    min-height: 56px;
    padding: 4px 12px 4px 10px;
    border-bottom: 1px solid var(--ok-border);
    background: var(--ok-panel);
    color: var(--ok-text);
  }
  .deck { display: flex; flex-direction: column; min-width: 0; max-width: 220px; line-height: 16px; }
  .deck-name { overflow: hidden; font-weight: 600; text-overflow: ellipsis; white-space: nowrap; }
  .deck-state { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: 11px; color: var(--ok-text-3); }
  .cluster { display: flex; align-items: center; gap: 2px; }
  .cluster.end { gap: 4px; }
  .middle { display: flex; justify-content: center; min-width: 0; }
  .tool { display: grid; place-items: center; width: 32px; height: 32px; padding: 0; border: 0; border-radius: 8px; background: none; color: var(--ok-text-2); cursor: pointer; transition: background 0.12s, color 0.12s; }
  .tool:hover:not(:disabled) { background: var(--ok-hover); color: var(--ok-text); }
  .tool:disabled { opacity: 0.35; cursor: default; }
  .tool[aria-pressed='true'] { background: var(--ok-selected); color: var(--ok-accent); }
  .wide { display: flex; align-items: center; gap: 4px; height: 32px; margin-left: 4px; padding: 0 14px; border: 1px solid var(--ok-border-strong); border-radius: 8px; background: var(--ok-panel); color: var(--ok-text); font: inherit; font-weight: 600; white-space: nowrap; cursor: pointer; }
  .wide:hover { background: var(--ok-hover); }
  .wide.primary { border-color: var(--ok-accent); background: var(--ok-accent); color: #fff; }
  .wide.primary:hover { filter: brightness(1.08); }
  .tool:focus-visible, .wide:focus-visible { outline: 2px solid var(--ok-accent); outline-offset: 2px; }
  .topbar.compact { padding: 2px 8px; }
  .topbar:has(:global(.conflict)) { flex-wrap: wrap; }
  .autosave { display: flex; align-items: center; gap: 6px; margin-right: 6px; font-size: 12px; white-space: nowrap; cursor: pointer; }
  .autosave input { appearance: none; position: relative; width: 28px; height: 16px; margin: 0; border-radius: 8px; background: var(--ok-border-strong); cursor: pointer; transition: background 0.15s; }
  .autosave input::after { content: ''; position: absolute; top: 2px; left: 2px; width: 12px; height: 12px; border-radius: 50%; background: #fff; transition: transform 0.15s; }
  .autosave input:checked { background: var(--ok-accent); }
  .autosave input:checked::after { transform: translateX(12px); }
  .autosave input:focus-visible { outline: 2px solid var(--ok-accent); outline-offset: 2px; }
  @container topbar (max-width: 720px) { .deck-name { display: none; } .deck { max-width: 90px; } }
</style>
