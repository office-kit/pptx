---
'@office-kit/pptx-editor': patch
---

Cut the editor's own JavaScript in the first download by more than half. The right pane, the outline and the context menu load while the slide is first drawn. The dialogs, the ribbon tabs behind Home, the Slide Master, Notes Page and Slide Sorter views, and the Japanese texts now load after the editor is shown, or as soon as they are needed, so bundle it with code splitting on. If one of them cannot be loaded, the editor says so and tries again the next time it is needed. The package also no longer contains Svelte's development checks.
