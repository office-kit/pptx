<script lang="ts">
  import { getShapeDescription } from '@office-kit/pptx';
  import { onMount, untrack } from 'svelte';
  import { getEditor } from '../core/context.ts';
  import { t } from '../i18n/i18n.svelte.ts';

  const editor = getEditor();
  // Objects with different texts start empty, so OK does not spread one of them by accident.
  const initial = untrack(() => {
    const texts = new Set(editor.selectedShapes().map((shape) => getShapeDescription(shape) ?? ''));
    return texts.size === 1 ? [...texts][0]! : '';
  });
  let description = $state(initial);
  let dialog: HTMLDialogElement;
  onMount(() => dialog.showModal());

  function submit(event: SubmitEvent) {
    event.preventDefault();
    if (description !== initial) editor.invoke('setShapeDescription', { description: description.trim() || null });
    editor.closeDialog();
  }
</script>

<dialog bind:this={dialog} aria-label={t('Alt Text')} onclose={() => editor.closeDialog()}>
  <form onsubmit={submit}>
    <header><strong>{t('Alt Text')}</strong><button type="button" class="ok-btn" aria-label={t('Close')} onclick={() => editor.closeDialog()}>✕</button></header>
    <label>{t('Describe this object for someone who cannot see it.')}
      <!-- svelte-ignore a11y_autofocus -->
      <textarea class="ok-input" rows="4" autofocus aria-label={t('Alt Text')} bind:value={description}></textarea>
    </label>
    <footer><button type="button" class="ok-btn" onclick={() => editor.closeDialog()}>{t('Cancel')}</button><button type="submit" class="ok-btn primary">{t('Apply')}</button></footer>
  </form>
</dialog>

<style>
  dialog { width: min(420px, 94vw); padding: 18px; border: 1px solid var(--ok-border); border-radius: var(--ok-radius-lg); background: var(--ok-panel); color: var(--ok-text); box-shadow: var(--ok-shadow-lg); }
  dialog::backdrop { background: #0006; }
  form { display: flex; flex-direction: column; gap: 16px; }
  header { display: flex; align-items: center; justify-content: space-between; }
  label { display: grid; gap: 8px; }
  textarea { resize: vertical; }
  footer { display: flex; justify-content: flex-end; gap: 8px; }
</style>
