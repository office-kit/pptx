<script lang="ts">
  import { getEditor } from '../core/context.ts';
  import { textTarget } from '../core/text-target.svelte.ts';
  import TextFormatBar from '../ui/TextFormatBar.svelte';

  const target = textTarget(getEditor());
</script>

<TextFormatBar ribbon formats={target.formats} displayFormats={target.displayFormats} fontFamilies={target.themeFonts} selected={target.enabled} onformat={target.apply} oncase={target.changeCase} onfontsize={target.stepFontSize} ontoggle={target.toggle} />
