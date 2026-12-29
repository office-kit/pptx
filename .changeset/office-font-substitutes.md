---
'@office-kit/pptx-preview': minor
'@office-kit/pptx-editor': patch
'@office-kit/pptx-dev': patch
---

Show Calibri and Cambria text at its real width on systems without those fonts: `@office-kit/pptx-preview/fonts.css` maps them to the bundled metric-compatible Carlito and Caladea, used only when no installed copy exists. The local preview loads it by itself; the editor redraws charts when a font arrives.
