<script lang="ts">
  // Opens the Agents pane of the page around the editor. The host owns the pane
  // and reports its state; the button does not exist until one announces it.
  import { getEditor } from '../core/context.ts';
  import { t } from '../i18n/i18n.svelte.ts';

  const editor = getEditor();
  let button = $state<HTMLButtonElement>();
  let handled = editor.agentsFocusRequest;
  $effect(() => {
    if (editor.agentsFocusRequest === handled) return;
    handled = editor.agentsFocusRequest;
    button?.focus();
  });
  function toggle() {
    window.parent.postMessage({ type: 'editor-command', action: 'agents' }, window.location.origin);
  }
</script>

{#if editor.agentsOpen !== null}
  <button bind:this={button} class="agents" aria-pressed={editor.agentsOpen} title={t('Agents')} onclick={toggle}><svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><path d="M8 1.5 9.4 6.6 14.5 8 9.4 9.4 8 14.5 6.6 9.4 1.5 8 6.6 6.6Z" /></svg><span>{t('Agents')}</span></button>
{/if}

<style>
  .agents { display: flex; align-items: center; gap: 5px; height: 26px; padding: 0 10px; font: inherit; font-size: 12px; color: var(--ok-text); border: 1px solid var(--ok-border-strong); border-radius: 6px; background: var(--ok-panel); cursor: pointer; white-space: nowrap; }
  .agents:hover { background: var(--ok-hover); }
  .agents svg { fill: none; stroke: currentColor; stroke-width: 1.2; stroke-linejoin: round; }
  .agents[aria-pressed='true'] { background: var(--ok-selected); border-color: var(--ok-selected-border); }
  .agents[aria-pressed='true'] svg { fill: var(--ok-accent); stroke: var(--ok-accent); }
</style>
