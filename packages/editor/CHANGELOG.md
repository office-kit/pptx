# @office-kit/pptx-editor

## 0.4.0

### Minor Changes

- 575ee1e: Empty placeholders say what goes in them, and one click starts typing. Changing a slide's layout adds the placeholders of the new layout and drops the empty ones of the old. Ctrl/Cmd+B, I and U also work in speaker notes, in the outline and on selected objects.
- f4ebf8e: The editor has one compact layout instead of the menu bar and ribbon. The top bar inserts text, shapes, images, charts and tables, a toolbar beside the selection formats it, the format panel holds the rest, and what concerns the whole deck is under one menu button.

  Removed from the editor: drawing with ink, rehearse timings, custom shows, notes page view, handout and notes masters, media bookmarks and fades, video corrections and recoloring, picture and shape style galleries, the symbol picker and the command palette. Files that hold these keep them, and `tools()` and `run()` still reach every library function.

- 84b3f61: A new slide shows the date, slide number and footer the deck already shows. A replaced image keeps its proportions inside the old frame, so a new logo is not stretched. The selection toolbar keeps clear of the slide's title and other objects where it can. The Undo and Redo tooltips name the edit, such as an agent's.
- 8a7f3f2: feat: edit the template on the canvas. "Edit template" opens the master and its layouts, where logos, text and slide numbers are selected and changed like objects on a slide. The panel sets the brand colors, fonts, footers and layout names, and adds placeholders to a layout. Masters and layouts are added and deleted from the list on the left.

### Patch Changes

- 33c3d2a: Text no longer shifts when you start editing it: line spacing, bullets, paragraph spacing, unwrapped lines and upright text use the same layout as the slide.
- 575ee1e: ⌘T opens the Font dialog for the speaker notes, so notes can take a font, size, color, superscript or subscript. Stepping the font size of a selected text box (⇧⌘> and ⇧⌘<) now also changes its last empty paragraph.
- 33c3d2a: Selecting, resizing, rotating and typing in a shape inside a resized group now follows the shape as it is drawn. Its outline and text used to look skewed while it was edited.
- 33c3d2a: Show Calibri and Cambria text at its real width on systems without those fonts: `@office-kit/pptx-preview/fonts.css` maps them to the bundled metric-compatible Carlito and Caladea, used only when no installed copy exists. The local preview loads it by itself; the editor redraws charts when a font arrives.
- 33c3d2a: Text in the browser preview wraps and aligns on tabs the same way at every zoom. Some browsers rounded letter widths to whole screen pixels, which moved custom tab stops by a pixel or two.
- Updated dependencies [33c3d2a]
- Updated dependencies [33c3d2a]
- Updated dependencies [33c3d2a]
- Updated dependencies [33c3d2a]
- Updated dependencies [8a7f3f2]
- Updated dependencies [b2c1edc]
- Updated dependencies [8a7f3f2]
- Updated dependencies [33c3d2a]
  - @office-kit/pptx-preview@0.24.0
  - @office-kit/pptx@0.31.0

## 0.3.4

### Patch Changes

- 1e81237: Cut the editor's own JavaScript in the first download by more than half. The right pane, the outline and the context menu load while the slide is first drawn. The dialogs, the ribbon tabs behind Home, the Slide Master, Notes Page and Slide Sorter views, and the Japanese texts now load after the editor is shown, or as soon as they are needed, so bundle it with code splitting on. If one of them cannot be loaded, the editor says so and tries again the next time it is needed. The package also no longer contains Svelte's development checks.

## 0.3.3

### Patch Changes

- 3ea1423: Require fflate 0.8.4. It fixes a hang in `unzip` / `unzipSync` and a crash when decompressing into an undersized output buffer.
- Updated dependencies [dccc0f2]
- Updated dependencies [3ea1423]
- Updated dependencies [7a27216]
  - @office-kit/pptx@0.30.1

## 0.3.2

### Patch Changes

- Updated dependencies [0f80c9e]
  - @office-kit/pptx@0.30.0
  - @office-kit/pptx-preview@0.23.0

## 0.3.1

### Patch Changes

- ff0c2ad: Equations (`<a14:m>`) in a paragraph now read as `math` elements of `getShapeParagraphElements` and `getTableCellParagraphs`, one per `<m:oMath>`. Each carries a typed `MathNode` tree (fractions, scripts, radicals, n-ary operators, delimiters, matrices, accents, functions and limits) plus its plain run text; other OMML elements read as `unsupported` nodes with their text. Code that switches on `kind` should handle the new `'math'` member; a `math` element's `format` is always `null`.

  The preview draws these equations in place of the blank it left before, in both text layouts, with display equations (`<m:oMathPara>`) at full size. Elements outside the modeled set are drawn as plain text in a dashed box and reported by `auditTextLayout` as `unsupported-math`. The editor keeps ignoring equations when it counts text offsets, as the core text-range functions do.

- Updated dependencies [20583aa]
- Updated dependencies [ff0c2ad]
- Updated dependencies [7778e29]
  - @office-kit/pptx@0.29.0
  - @office-kit/pptx-preview@0.22.0

## 0.3.0

### Minor Changes

- 1309cf4: The menu bar no longer shows items the editor can never run. Before, it listed every item of the reference desktop app's menus and disabled the ones the editor has no counterpart for, or that a web page cannot do (Print, Share, Export, Macro, SmartArt, the online picture and translation services, the whole Window menu, and so on), so users scanned past dozens of greyed-out entries to find the ones that work. Those items, the submenus left empty and the Window menu are now gone, and separators no longer double up. Items that are unavailable only in the current state (Cut with nothing selected, Symbol outside text, Slide Show without a host that presents) stay, disabled with the reason as their tooltip. The shortcuts of hidden items still do nothing rather than reach the browser, so ⌘P does not print the editor page.

## 0.2.4

### Patch Changes

- Updated dependencies [baf373a]
- Updated dependencies [bfeebf5]
  - @office-kit/pptx-preview@0.21.0

## 0.2.3

### Patch Changes

- Updated dependencies [5771bc3]
- Updated dependencies [cf910b2]
  - @office-kit/pptx@0.28.0
  - @office-kit/pptx-preview@0.20.0

## 0.2.2

### Patch Changes

- Updated dependencies [659a1ce]
- Updated dependencies [4eb151c]
- Updated dependencies [8cf577e]
- Updated dependencies [ad79d4c]
  - @office-kit/pptx@0.27.0
  - @office-kit/pptx-preview@0.19.0

## 0.2.1

### Patch Changes

- Updated dependencies [8cd5678]
- Updated dependencies [daeb020]
- Updated dependencies [328db2b]
- Updated dependencies [ee2313b]
  - @office-kit/pptx@0.26.0
  - @office-kit/pptx-preview@0.18.0

## 0.2.0

### Minor Changes

- 2bcceca: New entry `@office-kit/pptx-editor/headless` lets an agent revise a presentation without mounting the editor, in Node as well as the browser. `agentEditSchema` describes nine edits as one tool (`setShapeText`, `setTableCellText`, `setChartData`, `setShapeTextFormat`, `setShapeFill`, `setShapeBounds`, `removeShape`, `moveSlide`, `removeSlide`) in one compact JSON Schema, with text edits always keeping the formatting of unchanged text. `readForAgent` returns each slide's title, notes and shapes, `decodeAgentEdits` checks a batch and names every problem by its JSON Pointer from the tool input (`/edits/0/…`), and `applyAgentEdits` applies it, reporting which edit failed as an `AgentEditError`.

  The `listShapes` tool now also reports a chart's kind, title, categories and series values, and `tools()` includes `setChartData`.

### Patch Changes

- e46d45b: `compactPackage` now removes every part that cannot be reached from the package root (`/_rels/.rels`) through internal relationships, not only `/ppt/media/` parts. This drops the charts, embedded workbooks, notes slides and tags that `removeSlide` leaves behind, so the saved file no longer carries a removed slide's chart data. Any other part nothing points at, such as custom data added without a relationship, is removed too. If the root relationships do not reach `/ppt/presentation.xml`, nothing is removed. `getOrphanMediaPartNames` follows the same rule, so media used only by an unreachable part now counts as orphaned. In the editor, copied slides and shapes no longer carry the other slides' notes, charts and workbooks.
- Updated dependencies [3293e4a]
- Updated dependencies [3293e4a]
- Updated dependencies [e46d45b]
- Updated dependencies [a27d7f1]
- Updated dependencies [3293e4a]
- Updated dependencies [5307cf8]
- Updated dependencies [2bcceca]
- Updated dependencies [a27d7f1]
  - @office-kit/pptx@0.25.0
  - @office-kit/pptx-preview@0.17.0

## 0.1.1

### Patch Changes

- Updated dependencies [f403320]
  - @office-kit/pptx-preview@0.16.0

## 0.1.0

### Minor Changes

- 1c7d8ee: Agents in the browser can now read and edit the embedded editor's presentation through the `mountEditor` handle:

  - `selection()` returns the shapes the user selected as `ShapeRef`s (`{ slideIndex, slide, shapeId, name }`), and `resolveShape(presentation, ref)` finds such a shape again, throwing once it has been deleted.
  - `apply(label, edit)` runs `edit(presentation)` with the `@office-kit/pptx` API as one undo step named "Agent: label" (「エージェント: label」 in Japanese). An edit that throws is rolled back completely and `apply` rejects with its error.
  - `on('change', listener)` reports every kept edit with its source (`'user'` or `'agent'`), including Undo and Redo; `on('selectionchange', listener)` reports the user's selection.

- 52ff93e: A language model can now edit the embedded editor's presentation without per-function glue:

  - `tools()` returns every mutating `@office-kit/pptx` export as a tool definition (`{ name, description, input_schema }`, the shape the Anthropic Messages API takes; OpenAI takes `input_schema` as `parameters`). Names are the export names, descriptions their TSDoc, and input schemas JSON Schema (draft 2020-12) generated from their TypeScript signatures, with slides, shapes, cells and layouts passed as refs. `listSlides`, `listShapes`, `listLayouts` and `listComments` let the model find those refs. The definitions load on first use, so embeddings that do not call them do not download them.
  - `run(name, input)` checks the model's input against the tool's schema without coercing it, rejecting with every problem by its JSON Pointer for the model to correct, then runs the tool as one undo step named "Agent: name" and resolves with its result as JSON.

- c8512fe: Animations tab:

  - Effect Options lists the emphasis effects' own options. Spin has Direction and Amount (Quarter Spin to Two Spins), Grow/Shrink has Direction and Amount (Tiny, Smaller, Larger, Huge), and Transparency has Amount (25–100%). The colour effects show the theme and standard colour palette. The animation pane offers the same choices.
  - Exit Effects opens a gallery of tiles under the reference desktop app's group headings (Basic, Subtle, Moderate, Exciting), like Entrance and Emphasis. A narrow ribbon's Emphasis Effects button opens the same kind of gallery.
  - Picking a different effect gives it that effect's own default duration instead of keeping the old one.
  - Preview plays the spin angle, grow/shrink size and transparency amount that are set. Multi-part presets such as Bounce, Boomerang, Center Revolve, Rise Up, Float, Drop, Flip, Whip, Curve Up, Teeter, Wave, Pulse and Blink now follow each part's own timing.

- 167bdc1: The editor no longer links to this project's issue tracker. Help ▸ Feedback is gone from the menu bar of every editor mounted with `mountEditor`, so an application that embeds the editor shows no feedback entry point that leads its users outside the application.
- 88105a3: Long-running agents and hosts can hand the editor a version of the deck made elsewhere:

  - `propose(base, edited, { label, from })` merges `edited` (made from `base`) with the deck as it is now, including the user's unsaved edits. Changes to different slides, shapes, media and links combine into one undo step. When the same item changed on both sides, the title bar names each collision and the user keeps their edits or takes the proposed version (one undo step, so nothing is lost); the promise resolves with `{ status: 'applied' | 'kept-mine' | 'took-theirs' }` and the conflicts. `from: 'source'` is for a newer version of the file itself: the prompt speaks of the source, `'change'` reports `'source'`, and a result equal to what the host saved is not an unsaved change.
  - `@office-kit/pptx-editor/merge` exports the same three-way merge (`mergeDecks`, `describeConflict`) for Node and the browser.
  - New options: `fileName`, `autoSave` (the AutoSave switch, saving through `onSave` after each edit), `compact` (a slimmer title bar), `status` (your own element in the title bar) and `isolate: false` (render without a shadow root, for a page that is the editor's alone). `onSave` may resolve `false` to leave the deck unsaved without a message.
  - New on the handle: `open(pptx, { fileName, unsaved })`, `save()`, `dirty`, `locale`, and the `'dirtychange'` and `'localechange'` events.

- c535941: feat: copy slides and objects to the system clipboard. Copying slides or objects in the editor now puts them on the clipboard for other presentation apps and documents: slides and drawn objects paste there as pictures at their size on the slide, and text boxes and tables copied on their own paste as text and tables. Another editor — in another tab or browser — pastes them back as editable slides and objects, with their pictures, layouts and themes. Pictures and text copied in other apps paste as a picture or a text box.

  feat: the slide thumbnail menu has **Download Selected Slides...**, which saves just the selected slides as a `.pptx` to import into another presentation app.

  feat: `renderSlideToSvg(pres, slide, { background: false })` draws only the slide's own shapes on a transparent surface, without the background or master and layout graphics.

- d92bbd7: Outline View now edits across slide boundaries as the reference desktop app's (Mac) outline does:

  - **Select across slides** by dragging with the mouse or Shift-clicking, as well as with Shift+arrow keys.
  - **Delete, Cut, typing, pasting and Enter** over a selection that crosses a slide title remove the slides whose titles are selected: the remaining text after the selection joins the paragraph where it starts, and the last slide's remaining body moves up. This now works from any title or body paragraph, not only from a title. Slides with other objects ask for confirmation first.
  - **Backspace** at the start of a slide title (or **Delete** at the end of the text before it) merges that slide into the previous one.
  - **Drag a bullet** to move the paragraph and its sub-points to any position, including another slide; dragging sideways changes their level, and dragging a top-level bullet left turns it into a new slide.
  - **Drag a slide icon to the right** to demote the slide into the previous slide's body.
  - **Drag selected text** to move it, or hold Option (Control elsewhere) to copy it, including into another slide.

  Each of these is one Undo step.

- fc1acfa: New package: embed the desktop-app-style presentation editor in your own web application.

  - `mountEditor(target, { source, locale, onSave })` opens a `.pptx` (or a new presentation) in `target` and returns a handle with `ready`, `snapshot()` and `destroy()`. `onSave` receives the `.pptx` bytes when the user saves; without it, saving downloads the file.
  - The editor renders in a shadow root: the page's styles do not reach it and its styles do not reach the page. Its keyboard shortcuts leave the page's own inputs alone, and several editors can share a page.
  - The package ships compiled JavaScript with the Svelte runtime bundled, so the host application needs no framework.

### Patch Changes

- 5e6bbc5: Built-in theme names are now neutral.

  - `createPresentation()` writes its theme as "Default Theme", with color, font and format schemes named "Default". Decks created earlier keep the names they were saved with.
  - The editor's Design tab names the first three themes Standard Theme, Classic Theme and Legacy Theme (標準テーマ, クラシック テーマ, レガシー テーマ), and the matching color sets and font pairs Standard, Classic and Legacy (標準, クラシック, レガシー). Picking one writes the new name into the deck. When an opened deck's color scheme uses the name another presentation app gives one of these sets, Theme Colors shows the editor's name for it.

- 74e4e7d: The editor and the dev tool no longer show third-party product names or our own branding in their UI.

  - **Editor.** The title bar starts with the File menu; the "◈ @office-kit/pptx Editor" mark is gone, so an embedded editor carries no brand. The Help menu's product-named help item is now "Editor Help" (エディター ヘルプ), the Tools menu's product-named add-ins item is "Add-ins..." (アドイン), and Share ▸ Send a Copy offers "PPTX Presentation". Tooltips for unavailable features describe what is missing (for example "Translation needs an online translation service.", "Macros (VBA) do not run in this editor.", "Soft edges are not available for text.") instead of naming a third-party product or service.
  - **Dev tool.** The preview, presenter and editor pages are titled "Presentation preview", "Presenter view" and "Presentation editor", and the scaffolded project instructions and agent prompts say "presentation" rather than naming a product.

- 3f4aefe: The READMEs and npm package descriptions describe compatibility in terms of presentation apps in general instead of naming a third-party product. The root README gains a Trademarks section. No code behaviour changes.
- 9d0754c: API documentation (the TSDoc shipped in the type declarations and in the editor's tool descriptions) no longer uses third-party product names. Behaviour that was checked against a specific desktop presentation app is now described as "the reference desktop app". The `@office-kit/pptx-dsl` package description and the `@office-kit/pptx-preview` npm keywords were reworded the same way. No API or output changes.
- af5b2b4: The chart API documentation (the TSDoc shipped in the type declarations and in the editor's tool descriptions) now says "spreadsheet" number formats and date system instead of naming a spreadsheet product. No API or output changes. The embedded chart workbook keeps its part name, `/ppt/embeddings/Microsoft_Excel_Worksheet{N}.xlsx`.
- ec775df: The editor's styled-text gallery is now called "Text Art" (テキスト アート) instead of using a third-party feature name: Insert ▸ Text Art, Shape Format and Table Design ▸ Text Art Styles (テキスト アートのスタイル), Text Art Quick Styles (テキスト アートのクイック スタイル) and Clear Text Art (テキスト アートのクリア). The presets and what they write are unchanged.
- ec775df: `TextFormat.bold` and `TextFormat.spc` accept `null`, which removes the `b` / `spc` attribute so the run inherits its weight and character spacing again. `false` and `0` still write `b="0"` / `spc="0"`, which override an inherited bold or spacing.

  The editor's Text Art Quick Styles now remove bold and character spacing that a preset does not set, as the reference desktop app does, instead of writing `b="0"` and `spc="0"`. Text whose list style or placeholder makes it bold or spaced keeps that look after applying such a preset.

- 9cad210: Fixed: Video Format ▸ Poster Frame ▸ Reset could occasionally set a blank, fully transparent poster instead of the video's first frame (seen in Chromium on Linux). Reset now waits until the first frame has actually painted before saving it as the poster.
- Updated dependencies [c8512fe]
- Updated dependencies [4410413]
- Updated dependencies [d8e455d]
- Updated dependencies [0d26527]
- Updated dependencies [c535941]
- Updated dependencies [550b55c]
- Updated dependencies [afe80eb]
- Updated dependencies [5e6bbc5]
- Updated dependencies [3f4aefe]
- Updated dependencies [946dac4]
- Updated dependencies [9d0754c]
- Updated dependencies [af5b2b4]
- Updated dependencies [1d447f8]
- Updated dependencies [acb95fc]
- Updated dependencies [21d59f7]
- Updated dependencies [1d447f8]
- Updated dependencies [2912bdc]
- Updated dependencies [ec775df]
- Updated dependencies [6ac3ead]
- Updated dependencies [197b737]
- Updated dependencies [24a6ae0]
  - @office-kit/pptx@0.24.0
  - @office-kit/pptx-preview@0.15.0
