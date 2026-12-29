<script lang="ts">
  import { type CoreProperties, getCoreProperties, setCoreProperties } from '@office-kit/pptx';
  import { onMount, untrack } from 'svelte';
  import { getEditor } from '../core/context.ts';
  import { t } from '../i18n/i18n.svelte.ts';

  const editor = getEditor();
  const doc = editor.doc;
  const FIELDS = [
    ['title', 'Title'], ['creator', 'Author'], ['subject', 'Subject'],
    ['keywords', 'Keywords'], ['description', 'Description'],
  ] as const satisfies readonly (readonly [keyof CoreProperties, string])[];
  const initial = untrack(() => getCoreProperties(doc.pres));
  const values = $state(Object.fromEntries(FIELDS.map(([key]) => [key, initial?.[key] ?? ''])));
  let dialog: HTMLDialogElement;
  onMount(() => dialog.showModal());

  function submit(event: SubmitEvent) {
    event.preventDefault();
    const changed = FIELDS.filter(([key]) => values[key] !== (initial?.[key] ?? ''));
    if (changed.length)
      doc.transact(t('Properties'), () => setCoreProperties(doc.pres, Object.fromEntries(changed.map(([key]) => [key, values[key] || null]))));
    editor.closeDialog();
  }
</script>

<dialog bind:this={dialog} aria-label={t('Properties')} onclose={() => editor.closeDialog()}>
  <form onsubmit={submit}>
    <header><strong>{t('Properties')}</strong><button type="button" class="ok-btn" aria-label={t('Close')} onclick={() => editor.closeDialog()}>✕</button></header>
    {#each FIELDS as [key, label] (key)}
      <label>{t(label)}<input class="ok-input" bind:value={values[key]} /></label>
    {/each}
    <footer><button type="button" class="ok-btn" onclick={() => editor.closeDialog()}>{t('Cancel')}</button><button type="submit" class="ok-btn primary">{t('Apply')}</button></footer>
  </form>
</dialog>

<style>
  dialog { width: min(420px, 94vw); padding: 18px; border: 1px solid var(--ok-border); border-radius: var(--ok-radius-lg); background: var(--ok-panel); color: var(--ok-text); box-shadow: var(--ok-shadow-lg); }
  dialog::backdrop { background: #0006; }
  form { display: flex; flex-direction: column; gap: 12px; }
  header { display: flex; align-items: center; justify-content: space-between; }
  label { display: grid; gap: 4px; font-size: 12px; color: var(--ok-text-2); }
  footer { display: flex; justify-content: flex-end; gap: 8px; }
</style>
