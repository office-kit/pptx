---
'@office-kit/pptx': patch
---

`setCoreProperties` now writes `xsi:type="dcterms:W3CDTF"` on `dcterms:created` and `dcterms:modified` (ECMA-376 Part 2 §11.2 [M4.5]). Without it, the reference desktop app on macOS could offer to repair the deck. This also covers `touchModified`. An existing date element gets the attribute when its value is set, and the other attributes on it are kept.

Clearing `created` or `modified` with `null` now removes the element instead of leaving it empty, because an empty date is not a valid W3CDTF value. `getCoreProperties` still returns `null` for a cleared date.
