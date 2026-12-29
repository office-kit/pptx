<h1 align="center">@office-kit/pptx</h1>

<p align="center">
  <strong>Read, edit and write <code>.pptx</code> files in TypeScript.</strong><br />
  In Node.js and the browser. The slides stay fully editable.
</p>

<p align="center">
  <a href="https://www.npmjs.com/package/@office-kit/pptx"><img alt="npm" src="https://img.shields.io/npm/v/@office-kit/pptx" /></a>
  <a href="https://github.com/office-kit/pptx/actions/workflows/ci.yml"><img alt="CI" src="https://github.com/office-kit/pptx/actions/workflows/ci.yml/badge.svg" /></a>
  <a href="https://github.com/office-kit/pptx/blob/main/LICENSE"><img alt="license" src="https://img.shields.io/npm/l/@office-kit/pptx" /></a>
</p>

<p align="center">
  <a href="https://office-kit.github.io/pptx/editor"><b>Try the editor</b></a> ·
  <a href="https://office-kit.github.io/pptx/repl"><b>REPL</b></a> ·
  <a href="https://office-kit.github.io/pptx/"><b>Documentation</b></a>
</p>

![Six slides made from one TSX file: a cover, a summary, two charts, a roadmap and a table](https://raw.githubusercontent.com/office-kit/pptx/main/docs/images/slides.webp)

<p align="center"><sub>Every slide above comes from <a href="https://github.com/office-kit/pptx/blob/main/packages/dsl/examples/board-deck.tsx">one TSX file</a>. The text, charts and table are native objects.</sub></p>

## Fill in a template

A designer makes the deck. Your code fills it in, and the rest of the file stays as it was.

```sh
npm install @office-kit/pptx
```

```ts
import { loadPresentation, replaceTokensInPresentation, savePresentation } from '@office-kit/pptx';

const pres = await loadPresentation(templateBytes);
replaceTokensInPresentation(pres, { name: 'Alice', date: '2026-12-01' }); // {{name}}, {{date}}
const out: Uint8Array = await savePresentation(pres);
```

You can also add slides, charts, tables, images, video, notes, comments, transitions and animations. See the [API guide](https://github.com/office-kit/pptx/blob/main/docs/api-guide.md).

## Create slides with AI

Start a project with a live preview, then ask Claude Code or Codex for changes beside the slide:

```sh
npx --yes @office-kit/pptx-dev@latest init my-slides && cd my-slides && npm install && npm run dev
```

Slides are typed TSX, so an agent can write them and you can review them:

```tsx
import { Chart, Presentation, Slide, Text } from '@office-kit/pptx-dsl';

export default (
  <Presentation>
    <Slide>
      <Text x={0.8} y={0.6} width={11.7} height={0.9} size={36} bold>
        Revenue grew 64% in four quarters
      </Text>
      <Chart
        x={0.8}
        y={1.8}
        width={11.7}
        height={5}
        spec={{
          kind: 'column',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [{ name: 'Revenue ($M)', values: [4.2, 4.9, 5.8, 6.9], color: '#1E4FFF' }],
        }}
      />
    </Slide>
  </Presentation>
);
```

![The slide this code makes: a headline over a column chart](https://raw.githubusercontent.com/office-kit/pptx/main/docs/images/code-to-slide.png)

In Claude Code, the [plugin](https://office-kit.github.io/pptx/docs/authoring) sets the project up for you.

## Put an editor in your app

![The editor with a chart selected and a small toolbar above it](https://raw.githubusercontent.com/office-kit/pptx/main/docs/images/editor.webp)

```ts
import { mountEditor } from '@office-kit/pptx-editor';

mountEditor(document.getElementById('editor')!, { source: pptxBytes, onSave: upload });
```

## Packages

| Package                                                                                            | Use it to                                   |
| -------------------------------------------------------------------------------------------------- | ------------------------------------------- |
| `@office-kit/pptx`                                                                                 | Read, edit and write `.pptx` files          |
| [`@office-kit/pptx-dsl`](https://github.com/office-kit/pptx/tree/main/packages/dsl#readme)         | Write slides in TSX                         |
| [`@office-kit/pptx-dev`](https://github.com/office-kit/pptx/tree/main/packages/dev#readme)         | Preview, edit and export a TSX deck locally |
| [`@office-kit/pptx-editor`](https://github.com/office-kit/pptx/tree/main/packages/editor#readme)   | Embed the slide editor in a web app         |
| [`@office-kit/pptx-preview`](https://github.com/office-kit/pptx/tree/main/packages/preview#readme) | Render slides to SVG or PNG                 |

For other files, see [`@office-kit/xlsx`](https://github.com/office-kit/xlsx) and [`@office-kit/docx`](https://github.com/office-kit/docx).

## Why this library

- **Opens existing decks.** Content it does not model, such as SmartArt, is kept when you save. [PptxGenJS](https://github.com/office-kit/pptx/blob/main/docs/comparison-with-pptxgenjs.md) only creates new files.
- **Valid output.** CI checks the files with the Open XML SDK validator and the ECMA-376 schemas.
- **Small.** One runtime dependency, and bundlers drop what you don't import.

It is still 0.x, so a minor release can change the API: pin a version. See [what is supported](https://github.com/office-kit/pptx/blob/main/docs/scope-and-validation.md).

## Contributing

Read [CLAUDE.md](https://github.com/office-kit/pptx/blob/main/CLAUDE.md) first. To set up:

```sh
git clone --recurse-submodules https://github.com/office-kit/pptx.git
cd pptx && pnpm install && pnpm test
```

## License

[MIT](https://github.com/office-kit/pptx/blob/main/LICENSE)

Not affiliated with or endorsed by Microsoft. PowerPoint is a trademark of the Microsoft group of companies.

Keynote is a trademark of Apple Inc., and Google Slides is a trademark of Google LLC. Office Kit is not affiliated with or endorsed by either.
