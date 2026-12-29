# @office-kit/pptx-editor — architecture

A compact presentation editing UI built **entirely on the `@office-kit/pptx` public
API**, in Svelte 5. Hosts embed it with `mountEditor` (`index.ts`; see the
[package README](../README.md)); the docs site serves it that way at `/editor`.
`@office-kit/pptx-dev` mounts it the same way in its local development preview
(`packages/dev/src/editor-host.ts`), which persists edits and hands source
rebuilds to `propose`; only the preview frame's `postMessage` protocol goes
through the unstable `internal` entry (`internal.ts`). See
[the development-tool README](../../dev/README.md). The three-way merge behind
`propose` is `merge/deck-merge.ts`, also published as the `merge` entry.

`mountEditor` renders into a shadow root. Code that listens on `window` or
`document`, reads the focused element or the text selection, or queries the DOM
must go through `core/dom-root.ts` and `EditorController.shell` so it sees the
nodes inside that root; window-level shortcuts check `EditorController.ownsEvent`
so they leave the host page and other editors alone.

The design goal is _the smallest interface that still does what people actually
change in a deck_, next to an agent that can call every capability of the
library (`tools()` and `run()`). Each thing has one place: do not add a second
control for something the editor already does, and leave out what hardly anyone
uses. What a file holds and the editor cannot edit is kept as it is. Generated registry checks track API dispatch coverage;
browser tests must separately establish usable editing workflows.

## What loads when

`mountEditor` shows the editor with the top bar, the canvas and the thumbnails.
`ui/panes.ts` (the right pane, the outline and the context menu) starts loading
at the same time, but the slide does not wait for it. `ui/dialogs.ts` and
`ui/views.ts` each group components that are not on screen yet, and are loaded with
`import()` when the browser is idle, or at once when the user gets there first
(`core/lazy.svelte.ts`). The Japanese texts (`i18n/ja.ts`) load before the first
render when that is the language in use, and the agent tool schemas on the first
`tools()` or `run()`. Import a new dialog or view through its group;
`test/bundle.test.mjs` guards the split.

## API dispatch coverage

The library exposes ~440 public functions. The ones a UI must surface as an
**operation** are the _mutating_ (state-changing) exports — every `add*`,
`set*`, `clear*`, `remove*`, `insert*`, … The live count is the `count` field
of `manifest/capabilities.generated.json`; it moves whenever the API grows, so
it is deliberately not repeated here.

That set is the registry coverage target:

1. **`manifest/generate.mjs`** type-checks the library, enumerates the mutating
   exports by verb prefix, turns each signature into an operand + parameter
   schema, and writes **`manifest/capabilities.generated.json`** — one entry per
   mutating export.
2. **`core/registry.ts`** turns _every_ manifest entry into a runnable Command
   that dispatches to the real library function by name (`pptx[id](operand,
   …args)`). No stubs: a command is bound to an actual callable or it fails.
3. **`test/editor-capability-coverage.test.ts`** (in the library's own vitest
   suite) independently re-derives the mutating-export set from the compiled
   library and asserts it equals the manifest exactly, and that every id is a
   real callable. If someone adds a new `setX` authoring function, **`pnpm
   test` fails** until it is manifested — and therefore wired into the editor.
4. **`test/editor-command-smoke.test.ts`** drives the registry end-to-end
   (author a shape → fill → move → save → reload) to prove the wiring executes,
   not just type-checks.

These checks detect missing registry entries. They do not prove that every
operation has a complete, accessible user interface. `packages/editor/test` tests the
rune-backed history model, `packages/editor/test/browser` embeds the built package
in a plain page, and `packages/dev/test/browser` exercises the bundled
editor and saved PPTX content.

## How a capability reaches the user

Every capability is a command an agent can run (`core/agent-tools.ts`). The
interface offers the ones people reach for, each in one place:

- **Top bar** (`ui/TopBar.svelte`) — undo, what to insert (`ui/InsertBar.svelte`),
  find and replace, comments, the format panel, presenting and saving.
- **Selection toolbar** (`canvas/SelectionToolbar.svelte`) — the changes made most
  often to the selected object or text, beside it.
- **Format panel** (`panels/PropertiesPanel.svelte`) — the rest of the selection's
  formatting; the slide's or the template's when nothing is selected.
- **Menu button** (`ui/MenuBar.svelte`) — what concerns the whole deck: file, view,
  show and language. The table behind it (`core/menubar-native.ts`) also holds the
  reference desktop app's shortcuts for commands that live elsewhere
  (`core/menubar-shortcuts.ts`, `ui/menubar-commands.ts`).
- **Direct manipulation** (`canvas/SlideCanvas.svelte`) — the shape moves for
  real on every frame (`applyLive` re-renders the slide via the preview renderer,
  ~6ms; the whole gesture is one undo step committed on release), with:
  - **smart-guide snapping** (`canvas/snapping.ts`) — edges/centres snap to other
    shapes and the slide, drawing pink guide lines;
  - **multi-select** via marquee (rubber-band on empty canvas) and Shift-click,
    with group move, proportional corner resize and a shared rotation handle;
  - handles to resize in the object’s rotated axes (Shift preserves aspect ratio),
    a top handle to rotate (Shift = 15° steps), double-click
    to edit text;
  - **keyboard**: arrow-nudge (Shift = coarse), Delete, and the reference desktop app's menu
    shortcuts (⌘D duplicate, ⌘C/X/V, ⌘A, ⌘+/⌘- zoom …; Ctrl works for ⌘ unless
    the reference desktop app gives the Control chord its own command);
  - **zoom / fit** (auto-fit to the viewport, manual zoom in the status bar);
  - a **right-click context menu** (`ui/ContextMenu.svelte`).

  These all funnel through the controller's actions and the same undoable
  command path, so direct manipulation and the panel never diverge.

## Dialogs

A command that needs more than a click has a dialog of its own, listed in
`DialogId` (`core/controller.svelte.ts`) and opened with `openDialog`. A dialog
shows the current values, not empty fields.

## State & undo

`core/document.svelte.ts` holds the live `PresentationData` in `$state.raw` and
drives re-render with a `version` counter (the library mutates its object graph
in place; deep-proxying fights that). Undo/redo snapshots by **serializing to
`.pptx` bytes** (`savePresentation`/`loadPresentation`) — the library's
guaranteed round-trip — because the model's real state hangs off a symbol-keyed
`OpcPackage` that `structuredClone` silently corrupts. Edits stay synchronous;
snapshots are taken asynchronously (one per discrete gesture).

## Regenerating the manifest

```
node packages/editor/src/manifest/generate.mjs
```

Run this whenever the library's authoring surface changes; the coverage test
tells you when it is needed (it runs the generator with `--check`). The
generator type-checks the library with the TypeScript compiler and also writes
`manifest/tools.generated.ts`, the model-facing tool schemas that
`core/agent-tools.ts` serves through `tools()` and `run()`. A capability whose
parameters have no JSON form, or that has no TSDoc, fails generation until it
gets one or is listed in `NOT_TOOLS` with the reason. Never edit either file by
hand.

## Development preview integration

The same editor is available as a site route and bundled in the development
preview. Completion requirements and remaining work are tracked in [the editor preview roadmap](../../../docs/editor-preview-roadmap.md).
Command discovery is not proof of complete editing workflows; browser interaction
and persistence checks are required for each supported workflow.

## Trademarks

Not affiliated with or endorsed by Microsoft. PowerPoint is a trademark of the Microsoft group of companies.
The editor ships no third-party icons, artwork, fonts or text.
