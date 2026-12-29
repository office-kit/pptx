<script lang="ts">
  // How the selected video or audio plays during the show.
  import { getShapeId, getShapeMedia, getShapeMediaPlayback, setShapeMediaPlayback, type MediaPlayback } from '@office-kit/pptx';
  import { getEditor } from '../core/context.ts';
  import { getMediaPreview } from '../core/media-preview.svelte.ts';
  import { t } from '../i18n/i18n.svelte.ts';
  import MediaTrimDialog from '../ui/MediaTrimDialog.svelte';

  // The reference desktop app (Mac) writes numSld=999 when Play Across Slides is enabled.
  const ACROSS_SLIDES = 999;
  const editor = getEditor();
  const doc = editor.doc;
  const preview = getMediaPreview(editor);
  let error = $state('');
  let trimOpen = $state(false);

  const selected = $derived.by(() => {
    doc.version;
    const shapes = editor.selectedShapes();
    const shape = shapes.length === 1 ? shapes[0]! : null;
    const media = shape && getShapeMedia(shape);
    const playback = shape && getShapeMediaPlayback(shape);
    return shape && media && playback ? { shape, media, playback } : null;
  });
  const locked = $derived(editor.selectionLocked());

  function apply(label: string, options: Partial<MediaPlayback>) {
    const shape = selected?.shape;
    if (!shape) return;
    try {
      doc.transact(t(label), () => setShapeMediaPlayback(shape, options));
      error = '';
    } catch (cause) {
      error = cause instanceof Error ? cause.message : String(cause);
    }
  }
  function changeDelay(input: HTMLInputElement) {
    if (input.reportValidity()) apply('Start delay', { delayMs: Math.round(input.valueAsNumber * 1000) });
  }
  function openTrim() {
    if (!selected) return;
    preview.command('pause', getShapeId(selected.shape));
    trimOpen = true;
  }
</script>

{#snippet check(label: string, checked: boolean, change: (on: boolean) => void)}
  <label class="check"><input type="checkbox" {checked} disabled={locked} onchange={(event) => change(event.currentTarget.checked)} />{t(label)}</label>
{/snippet}

{#if selected}
  {@const { media, playback } = selected}
  {#if trimOpen}<MediaTrimDialog shape={selected.shape} onclose={() => (trimOpen = false)} />{/if}
  <section aria-label={t('Playback')}>
    <strong>{t('Playback')}</strong>
    <label>{t('Start')}
      <select class="ok-input" aria-label={t('Start')} disabled={locked} value={playback.autoplay ? 'automatic' : 'click'} onchange={(event) => apply('Start', { autoplay: event.currentTarget.value === 'automatic' })}>
        <option value="automatic">{t('Automatically')}</option>
        <option value="click">{t('When Clicked On')}</option>
      </select>
    </label>
    {#if playback.autoplay}
      <label>{t('Start delay (seconds)')}<input class="ok-input" type="number" min="0" step="0.001" required disabled={locked} value={(playback.delayMs ?? 0) / 1000} onchange={(event) => changeDelay(event.currentTarget)} /></label>
    {/if}
    <label>{t('Volume')}<input type="range" min="0" max="1" step="0.05" aria-label={t('Volume')} disabled={locked || playback.muted} value={playback.volume} onchange={(event) => apply('Volume', { volume: event.currentTarget.valueAsNumber })} /></label>
    {@render check('Mute', playback.muted, (muted) => apply('Mute', { muted }))}
    {@render check('Loop until stopped', playback.loop, (loop) => apply('Loop until stopped', { loop }))}
    {#if media.kind === 'audio'}
      {@render check('Play Across Slides', (playback.slideCount ?? 1) > 1, (on) => apply('Play Across Slides', { slideCount: on ? ACROSS_SLIDES : 1 }))}
    {:else if media.kind === 'video'}
      {@render check('Play Full Screen', playback.fullScreen, (fullScreen) => apply('Play Full Screen', { fullScreen }))}
    {/if}
    {@render check('Hide when not playing', playback.hideWhenStopped, (hideWhenStopped) => apply('Hide when not playing', { hideWhenStopped }))}
    {#if media.kind !== 'online'}<button class="ok-btn" disabled={locked} onclick={openTrim}>{t(media.kind === 'video' ? 'Trim Video' : 'Trim Audio')}</button>{/if}
    {#if error || preview.state.error}<p role="alert">{error || preview.state.error}</p>{/if}
  </section>
{/if}

<style>
  section { display: grid; gap: 10px; padding: 12px; border-bottom: 1px solid var(--ok-border); }
  strong { font-size: 12px; }
  label { display: grid; gap: 6px; font-size: 11px; }
  .check { display: flex; align-items: center; gap: 6px; }
  .check input { margin: 0; }
  input { accent-color: var(--ok-accent); }
  p { margin: 0; color: var(--ok-danger, #b42318); font-size: 11px; }
</style>
