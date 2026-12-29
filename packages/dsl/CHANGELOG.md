# @office-kit/pptx-dsl

## 0.18.0

### Patch Changes

- Updated dependencies [b2c1edc]
- Updated dependencies [8a7f3f2]
- Updated dependencies [33c3d2a]
  - @office-kit/pptx@0.31.0

## 0.17.0

### Patch Changes

- Updated dependencies [0f80c9e]
  - @office-kit/pptx@0.30.0

## 0.16.0

### Patch Changes

- 20583aa: `setShapeTextFormat` without a range (and so a DSL `Text`'s `size`, `color`, `bold`, …) now also formats the shape's equations and their fallback text. Equations keep their Cambria Math face; the fallback text takes the font too. The DSL README describes writing equations through `paragraphs`.
- Updated dependencies [20583aa]
- Updated dependencies [ff0c2ad]
- Updated dependencies [7778e29]
  - @office-kit/pptx@0.29.0

## 0.15.0

### Minor Changes

- b974295: Added `fonts` to `Presentation`: `<Presentation fonts={{ minorLatin: 'Arial', majorLatin: 'Arial' }}>` sets the theme's body and heading typefaces (the same fields as `setPresentationFonts`). Text, tables and charts that name no font inherit them. Before, a deck could only set a font on each `Text`, so its charts kept the theme's Calibri while the slides used another font. Setting `textStyle.font` on each chart instead did not help Japanese or Chinese decks, because a chart's `textStyle.font` names one typeface for Latin and East Asian text alike, while the theme keeps its own East Asian and per-script fonts.

### Patch Changes

- Updated dependencies [5771bc3]
  - @office-kit/pptx@0.28.0

## 0.14.0

### Patch Changes

- Updated dependencies [659a1ce]
- Updated dependencies [4eb151c]
- Updated dependencies [8cf577e]
- Updated dependencies [ad79d4c]
  - @office-kit/pptx@0.27.0

## 0.13.0

### Patch Changes

- Updated dependencies [8cd5678]
  - @office-kit/pptx@0.26.0

## 0.12.0

### Minor Changes

- 3293e4a: `Table` now throws when its `columnWidths` do not add up to its `width` (a difference of 0.01 in or more). The column widths decide how wide the table is drawn, so a mismatch was exported silently and the table overflowed or fell short of the space laid out for it.

### Patch Changes

- Updated dependencies [3293e4a]
- Updated dependencies [3293e4a]
- Updated dependencies [e46d45b]
- Updated dependencies [a27d7f1]
- Updated dependencies [2bcceca]
- Updated dependencies [a27d7f1]
  - @office-kit/pptx@0.25.0

## 0.11.0

### Patch Changes

- 946dac4: The READMEs describe compatibility in terms of presentation apps in general instead of naming a third-party product.
- 9d0754c: API documentation (the TSDoc shipped in the type declarations and in the editor's tool descriptions) no longer uses third-party product names. Behaviour that was checked against a specific desktop presentation app is now described as "the reference desktop app". The `@office-kit/pptx-dsl` package description and the `@office-kit/pptx-preview` npm keywords were reworded the same way. No API or output changes.
- Updated dependencies [c8512fe]
- Updated dependencies [4410413]
- Updated dependencies [d8e455d]
- Updated dependencies [0d26527]
- Updated dependencies [550b55c]
- Updated dependencies [afe80eb]
- Updated dependencies [5e6bbc5]
- Updated dependencies [3f4aefe]
- Updated dependencies [9d0754c]
- Updated dependencies [af5b2b4]
- Updated dependencies [1d447f8]
- Updated dependencies [acb95fc]
- Updated dependencies [21d59f7]
- Updated dependencies [2912bdc]
- Updated dependencies [ec775df]
- Updated dependencies [197b737]
- Updated dependencies [24a6ae0]
  - @office-kit/pptx@0.24.0

## 0.10.0

### Patch Changes

- Updated dependencies [e860ae8]
- Updated dependencies [089140c]
- Updated dependencies [8db2360]
  - @office-kit/pptx@0.23.0

## 0.9.0

### Minor Changes

- 4b27073: `@office-kit/pptx-dsl/source-edit` adds `planPropEdit`, which rewrites `x`, `y`, `width`, `height` and `rotation` on the JSX element that created a shape. A literal becomes the shortest decimal that reproduces the exact OOXML value (whole EMU, or 60000ths of a degree); any other expression keeps its meaning and gains a delta (`x={col * 2.5}` → `x={col * 2.5 + 0.3}`) that later edits fold into; a missing prop is inserted. It refuses spread attributes, non-shape elements and non-numeric values with a reason code, like `planTextEdit`.

### Patch Changes

- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
- Updated dependencies [e18d19d]
  - @office-kit/pptx@0.22.0

## 0.8.0

### Minor Changes

- 3c326b7: feat: trace a compiled shape back to the TSX that created it, and edit literal text without a filesystem

  - `getShapeJsxSources(shape)` returns the source locations (1-based line and column, outermost first) of the elements that were being evaluated when `compile()` created the shape, when the deck was built with the dev JSX transform. A shape made by a component, including a prebuilt one, carries the component's call site.
  - A component that returns an element with its own source location now keeps that location under its call site, so compile errors name both.
  - New `@office-kit/pptx-dsl/source-edit` subpath: `planTextEdit` and `verifyTextEdit` apply the dev preview's literal text-edit rules to source strings and report failures as reason codes (`invalid`, `not-unique-on-slide`, `not-found`, `ambiguous`, `slide-count-changed`, `other-slides-changed`, `text-mismatch`). An `anchor` from `getShapeJsxSources` narrows the search to one element. `typescript` is an optional peer dependency needed only by this subpath.

## 0.7.0

### Minor Changes

- Updated dependencies [28731c2]
  - @office-kit/pptx@0.21.0

## 0.6.0

### Minor Changes

- 4235418: fix: `Text` with `bullets` crashed on `@office-kit/pptx` 0.20.0 with `api.setShapeBullets is not a function`

  0.20.0 renamed `setShapeBullets` to `setShapeBulletStyle`. The DSL was updated in
  the same change but never republished, because its `>=0.17.0` peer range kept the
  new core in range and the release tooling only bumps peer dependents that fall out
  of range. npm and pnpm therefore installed the two together and every deck using
  `bullets` failed at render time.

  The peer range is now `^0.20.0`, so `@office-kit/pptx` 0.17–0.19 are no longer
  accepted. Upgrade the core package alongside this one.

## 0.5.0

### Minor Changes

- 36c4987: feat: `Fill` accepts `autoFit`

  `<Fill target={...} autoFit="normal">` sets text auto-fit on the placeholder it writes into, with the same values as `Text` (`'none'`, `'normal'`, `'shape'`). Text longer than a template placeholder can now be told to shrink without a `Raw` callback that selects the same shape a second time. Omitting `autoFit` keeps whatever the template's `<a:bodyPr>` says, as before.

- 36c4987: feat: rich runs and merges in `Table` cells

  `styleCell` and the cell styles (0.4.0) cover a cell's fill, format, alignment, anchor and borders. This adds the two things a style cannot express.

  - A cell in `rows` is a string or a cell object, `{ text }` or `{ paragraphs }` with optional `colSpan` / `rowSpan`. Strings behave as before and can be mixed with objects; an empty cell is the string `''`. The new exported types are `TableCell` and `TableCellSpec`.
  - `paragraphs` takes core `ParagraphSpec[]`, for bold or colored runs inside one cell. The merged cell style (`cellStyle`, `headerStyle`, `styleCell`) is the base of every run, so a run states only what differs; a `Raw` callback used to lose the table-wide size and color. The style's `align` applies unless a paragraph has its own. `styleCell` receives a rich cell's `value` as its run texts joined, one line per paragraph.
  - A merge is declared on its top-left cell with `colSpan` / `rowSpan`. `rows` stays a full rectangular grid and every covered position is written as `''`; any other content there is an error. Covered positions get no style and no `styleCell` call, because the merged block takes its fill and borders from its top-left cell.

- 36c4987: feat: `bullet` and `level` on single `Text` paragraphs

  `bullets` and `paragraphSpacing` (0.4.0) apply to every paragraph. This adds the per-paragraph half, for nested lists and for a heading line that stays out of the list.

  - Each entry of `paragraphs` accepts `bullet` (`'bullet'`, `'number'`, `'none'`, `{ char }`, `{ autoNum }`) and `level` next to the core `ParagraphSpec` fields. The new exported types are `TextParagraph` and `TextLevel`.
  - A paragraph's `bullet` wins over `bullets`, so `bullet: 'none'` exempts one line.
  - `level` is typed `0` to `8`, so `tsc` rejects a level outside that range. A nested bullet is indented deeper than its parent.
  - A nested list no longer needs a `Raw` callback that addresses paragraphs by index.

## 0.4.0

### Minor Changes

- 983eb10: feat: `Line` and `Group` elements, bullets and paragraph spacing on `Text`, text alignment on `Shape`, per-cell table styles

  These are the pieces a typical consulting-style slide needed `Raw` for:

  - `<Line x1 y1 x2 y2 color width />` draws a straight line (rules, dividers). It takes end points instead of bounds.
  - `<Group name>` groups the shapes its children create, so a card made of a panel, an accent bar and two text boxes moves and resizes as one object. Groups nest.
  - `Text` gains `bullets` (`'bullet'`, `'number'`, a custom character, …) and `paragraphSpacing={{ before, after }}` in points; both apply to every paragraph.
  - `Shape` gains `align` and `anchor` for its `text`, so a label can sit centred in a circle or an arrow.
  - `Table` cell styles gain `align` and `borders` (per side, width in points), and the new `styleCell={({ row, column, value }) => style}` callback styles one cell at a time: a coloured status column, a bold total row. Styles merge in the order `cellStyle`, `headerStyle`, `stripeFill`, `styleCell`.

  Existing decks compile to the same output.

## 0.3.0

### Minor Changes

- 71deec5: feat: embed video, audio and online video with `addSlideMedia`, and read them back with `getShapeMedia`

  - `addSlideMedia(slide, { kind: 'video' | 'audio', data, ... })` embeds a clip from bytes; `{ kind: 'online', url }` links an online video. YouTube watch / `youtu.be` / shorts URLs are rewritten to the embed URL; any other `http(s)` URL is stored as given, and anything else throws.
  - The container is detected from the bytes (mp4, m4v, mov, webm, avi, wmv, mp3, wav, m4a, ogg, wma); pass `format` to override. An undetectable clip, an unreadable `poster`, or a bad URL throws before anything is added to the package.
  - The new shape is a picture showing the poster frame: `setShapeImage` / `getShapeImageBytes` replace and read it. Without `poster`, a small built-in play-button image is used.
  - The slide gets the `<p:video>` / `<p:audio>` time node the reference desktop app writes itself, which is what makes the play controls appear in the slide show. Identical clip bytes are stored once per deck.
  - `getShapeMedia(shape)` returns `{ kind: 'video' | 'audio', partName, contentType, bytes }` or `{ kind: 'online', url }`, also for media authored by the reference desktop app, PptxGenJS or python-pptx. `findShapesWithMedia(slide)` lists a slide's clips.
  - `@office-kit/pptx-dsl` gains a `Media` element with the same `kind` / `data` / `url` / `poster` props. It now requires `@office-kit/pptx` >= 0.17.0.
  - `copyShape` gives the copied clip its own time node, `removeShape` / `clearSlideShapes` remove it, and `importSlide` now carries video / audio parts (copied once per clip) and online-video links across decks — previously an imported slide with media was left with dangling relationships.
  - `setShapeAnimation` now works on a slide that holds a clip but no animation yet (it used to throw), and `clearSlideAnimations` keeps clips' time nodes instead of removing their play controls.
  - fix: `duplicateSlide` copied a slide's video / audio bytes for every duplicate, because the library's video / audio / media relationship-type constants did not match the URIs the reference desktop app writes. Clips are now shared between the original and the duplicate, as documented.
  - `validatePresentation` reports a video / audio relationship whose part is missing, and a media time node whose shape is no longer on the slide.

## 0.2.0

### Minor Changes

- 4fe8fde: Add typed TSX authoring without a React or Vue runtime, including native text,
  shapes, images, tables and charts, template slide reuse and explicit editing,
  and a Raw callback escape hatch. Add local project initialization, PPTX export,
  template inspection and watch preview with error recovery, plus VSCode tasks
  and Claude Code authoring guidance.
