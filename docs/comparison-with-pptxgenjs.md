# How it differs from PptxGenJS

[PptxGenJS](https://github.com/gitbrent/PptxGenJS) is the established way to
generate a deck in JavaScript, and it is good at that job. The difference is
direction: **PptxGenJS writes new files; `@office-kit/pptx` reads, edits, and
writes.** If your deck starts from a template, or from a file a person made,
PptxGenJS cannot open it.

Compared against PptxGenJS 4.0.1:

|                                   | `@office-kit/pptx`                                                                                              | PptxGenJS                                                                        |
| --------------------------------- | --------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------- |
| Open and edit an existing `.pptx` | ✅ Load, change, save; unknown parts are preserved                                                              | ❌ Creates new files only                                                        |
| Templates                         | Any `.pptx` a designer made in a presentation app                                                               | Slide masters defined in code (`defineSlideMaster`)                              |
| Read back what is in a deck       | ✅ Every setter has a getter, plus deck-wide queries                                                            | ❌ The API is write-only                                                         |
| API shape                         | Tree-shakeable functions (`addSlideChart(slide, …)`)                                                            | One class with methods (`slide.addChart(…)`)                                     |
| Module formats                    | ESM only                                                                                                        | ESM, CommonJS, and a script-tag bundle                                           |
| Runtime dependencies              | 1 (`fflate`)                                                                                                    | 4 (`jszip`, `image-size`, `https`, `@types/node`)                                |
| Slide transitions                 | ✅                                                                                                              | ❌                                                                               |
| Animations                        | ✅ All 95 gallery presets                                                                                       | ❌                                                                               |
| Comments                          | ✅                                                                                                              | ❌ (speaker notes only)                                                          |
| Chart types you can author        | ✅ All 16 ECMA-376 plot types, incl. 3-D, stock, surface, pie-of-pie; combos, error bars, data table, date axis | Bar, line, area, pie, doughnut, scatter, bubble, radar, 3-D bar / bubble; combos |
| Audio, video, YouTube embeds      | ✅ Embedded from bytes (Node and browser), with read-back (`getShapeMedia`); clips de-duplicated per deck       | ✅ From a path or base64; write-only                                             |
| HTML `<table>` to slides          | ❌                                                                                                              | ✅ With automatic paging                                                         |
| Render a slide to an image        | ✅ SVG and PNG, via [`@office-kit/pptx-preview`](../packages/preview)                                           | ❌                                                                               |
| How output is checked             | Open XML SDK validator and ECMA-376 XSDs, in CI                                                                 | Manual runs in presentation apps before a release                                |

**Pick PptxGenJS** if you only ever generate new decks and need HTML-table
import, CommonJS, or a `<script>`-tag build.

**Pick `@office-kit/pptx`** if a template, an existing deck, or a validation
requirement is involved, or if you need to read a deck as well as write one.

The two also work together. Decks written by PptxGenJS are part of this
library's test fixtures (`test/pptxgenjs-compat.test.ts`), so you can generate
with PptxGenJS and post-process the result here.

## The same slide with PptxGenJS, the core API, and TSX

```ts
// PptxGenJS
import pptxgen from 'pptxgenjs';

const pptx = new pptxgen();
pptx.layout = 'LAYOUT_WIDE';
const slide = pptx.addSlide();
slide.addText('Q3 Review', { x: 1, y: 0.5, w: 8, h: 1, fontSize: 28, bold: true });
slide.addChart(
  pptx.ChartType.bar,
  [{ name: 'Revenue', labels: ['Q1', 'Q2'], values: [120, 180] }],
  {
    x: 1,
    y: 1.5,
    w: 8,
    h: 4,
    barDir: 'col',
  },
);
await pptx.writeFile({ fileName: 'out.pptx' });
```

```ts
// @office-kit/pptx: the Node barrel includes the core API and file helpers.
import * as pptx from '@office-kit/pptx/node';

const { inches } = pptx;
const pres = pptx.createPresentation();
const slide = pptx.addBlankSlide(pres);
const title = pptx.addSlideTextBox(slide, {
  x: inches(1),
  y: inches(0.5),
  w: inches(8),
  h: inches(1),
  text: 'Q3 Review',
});
pptx.setShapeTextFormat(title, { size: 28, bold: true });
pptx.addSlideChart(slide, {
  x: inches(1),
  y: inches(1.5),
  w: inches(8),
  h: inches(4),
  spec: {
    kind: 'column',
    categories: ['Q1', 'Q2'],
    series: [{ name: 'Revenue', values: [120, 180] }],
  },
});
await pptx.savePresentationToFile(pres, 'out.pptx');
```

```tsx
// @office-kit/pptx-dsl — deck.tsx
import { Presentation, Slide, Text, Chart } from '@office-kit/pptx-dsl';

export default (
  <Presentation>
    <Slide>
      <Text x={1} y={0.5} width={8} height={1} size={28} bold>
        Q3 Review
      </Text>
      <Chart
        x={1}
        y={1.5}
        width={8}
        height={4}
        spec={{
          kind: 'column',
          categories: ['Q1', 'Q2'],
          series: [{ name: 'Revenue', values: [120, 180] }],
        }}
      />
    </Slide>
  </Presentation>
);
```

Save the TSX example as `deck.tsx` in an
[initialized authoring project](https://office-kit.github.io/pptx/docs/tsx), then
run `npx --no-install office-pptx build deck.tsx --out out.pptx`.

The core API uses explicit units (`inches(1)`, `cm(2.5)`, `pt(12)`). The DSL uses
inches for numeric geometry and points for font sizes, and compiles to the same
core model. Both produce editable native text and charts.
