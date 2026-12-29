# Scope, validation and compatibility

## Scope

The work is split into four levels. The `0.x` line covers levels 1–3 and part
of level 4. Items marked "post-1.0" are not implemented yet:

| Level | Capability                                                          | 0.x                             |
| ----- | ------------------------------------------------------------------- | ------------------------------- |
| L1    | Read an existing PPTX, save it back without corruption              | ✅                              |
| L2    | Template edit: text replacement, image swap, add slide from layout  | ✅                              |
| L3    | Authoring: shapes, text, tables, fills, effects, transforms, groups | ✅                              |
| L3    | Authoring on top of existing themes / masters / layouts             | ✅                              |
| L3    | Rebranding a deck: theme colors and theme fonts                     | ✅                              |
| L3    | Constructing new themes / masters / layouts from scratch            | ❌ post-1.0                     |
| L3    | Charts: all 16 plot types (incl. 3-D, stock, surface), and combos   | ✅                              |
| L4    | Notes, comments, transitions                                        | ✅                              |
| L4    | Simple animations (entrance / exit presets)                         | ✅                              |
| L4    | Audio / video / online video: embed, link and read back             | ✅                              |
| L4    | SmartArt authoring                                                  | ❌ post-1.0 (read pass-through) |
| L4    | Complex animation timing trees                                      | ❌ post-1.0                     |
| L4    | OLE / ActiveX authoring                                             | ❌ post-1.0 (read pass-through) |
| L4    | Document encryption (read + write)                                  | ❌ post-1.0                     |

Out-of-scope content is still **preserved on round-trip**. That is the L1
contract.

When NOT to use this:

- You need a **pixel-perfect** PPTX rendering (print, archival). The
  companion [`@office-kit/pptx-preview`](../packages/preview) package renders slides to
  SVG in the browser and to PNG on the server, and its closeness to LibreOffice
  is measured per slide and gated in CI (`site/fidelity`). It is a
  high-fidelity preview, not a spec-complete paint engine. For
  pixel-authoritative output, use a desktop presentation app itself or LibreOffice headless.
- You only generate new decks and need a feature that only PptxGenJS has
  ([comparison](comparison-with-pptxgenjs.md)). Use PptxGenJS.
- You want to convert PPTX to another format (Keynote, ODP). Out of scope
  forever; that is a renderer's job.

## How output is checked

- **Open XML SDK.** A CI job generates the sample decks and runs the Open XML
  SDK's `OpenXmlValidator` over them (`tools/ooxml-validate`). Any validation error
  fails the build.
- **ECMA-376 XSDs.** Emitted XML is validated against the official schemas
  with `xmllint` in the test suite (these tests skip on a machine without
  `xmllint`).
- **Real files and a parity corpus.** Fixture tests round-trip decks written
  by python-pptx and PptxGenJS, and `test/corpus` authors the same slide once
  with PptxGenJS and once with this library, then diffs the two drawing trees.
  The suite runs on Node 22, 24, and 26.
- **At runtime.** `validatePresentation(pres)` checks package invariants
  (missing relationships, dangling slide ids, duplicate shape ids, layouts
  without masters) in Node and the browser.

## Compatibility

- **Node**: >= 22.18 (CI runs 22, 24, and 26).
- **Browsers**: current and current-1 of Chrome, Firefox, Safari, Edge.
- **TypeScript**: >= 5.4 (for strict `satisfies` and `const` type parameters).
- **Output**: validated with the Open XML SDK and the ECMA-376 schemas (see
  [How output is checked](#how-output-is-checked)), and smoke-tested against
  the reference desktop app (current), Keynote (current), Google Slides, and
  LibreOffice Impress.
