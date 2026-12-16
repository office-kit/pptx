---
'@office-kit/pptx': patch
---

Fix `removeSlide` leaving a deck that the desktop app asks to repair. Google Slides keeps a relationship id in a `presentation.xml` extension, and after an export that id can be the one of a slide. Removing that slide left the extension pointing at a relationship that no longer exists. `removeSlide` now drops presentation extensions that refer to the removed slide, and `validatePresentation` reports any relationship reference in `presentation.xml` that has no relationship.
