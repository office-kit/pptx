# Core API guide

Examples for each capability of `@office-kit/pptx`, then a table of every function. The [recipes](https://office-kit.github.io/pptx/docs/recipes) and the [API reference](https://office-kit.github.io/pptx/api) are on the documentation site.

## Edit a template

```ts
import {
  findSlidePlaceholder,
  getSlides,
  loadPresentation,
  savePresentation,
  setShapeText,
} from '@office-kit/pptx';

const pres = await loadPresentation(existingPptxBytes);
const cover = getSlides(pres)[0]!;
const title = findSlidePlaceholder(cover, 'title');
if (title) setShapeText(title, 'Q3 Review');
const body = findSlidePlaceholder(cover, 'body');
if (body) setShapeText(body, 'Numbers up and to the right.');

const out: Uint8Array = await savePresentation(pres);
// Node:    fs.writeFile('out.pptx', out)
// Browser: new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' })
```

## Token-based template fill

```ts
import { loadPresentation, replaceTokensInPresentation, savePresentation } from '@office-kit/pptx';

const pres = await loadPresentation(templateBytes);
// Replaces `{{name}}`, `{{event}}`, `{{date}}` across every slide.
replaceTokensInPresentation(pres, { name: 'Alice', event: 'Re:Invent', date: '2026-12-01' });
const out = await savePresentation(pres);
```

## Build a deck from scratch (no template file)

`createPresentation()` returns an immediately-authorable deck — a slide
master, a default theme, and three layouts (`Blank`, `Title Slide`,
`Title and Content`) — with no slides yet. No `.pptx` template needed.

```ts
import {
  addContentSlide,
  addTitleSlide,
  createPresentation,
  findSlideLayoutByType,
  addSlide,
  findSlidePlaceholder,
  savePresentation,
  setShapeText,
} from '@office-kit/pptx';

// Defaults to 16:9; pass { size: '4:3' } for the classic ratio.
const pres = createPresentation();

// Sugar helpers pick the right layout by its locale-stable type token.
addTitleSlide(pres, 'Q3 Business Review');
addContentSlide(pres, { title: 'Agenda', body: 'Highlights and risks' });

// Or bind a layout explicitly. Prefer findSlideLayoutByType — it matches
// the `type` token (`'title'`, `'obj'`, `'blank'`), which is stable
// across the reference desktop app's UI languages. findSlideLayout(pres, 'Blank') matches
// the user-visible name, which is case-sensitive and localized.
const titleLayout = findSlideLayoutByType(pres, 'title')!;
const slide = addSlide(pres, { layout: titleLayout });
setShapeText(findSlidePlaceholder(slide, 'ctrTitle')!, 'Authored with @office-kit/pptx');

const out: Uint8Array = await savePresentation(pres);
```

## Add slides to your own template

```ts
import {
  addSlide,
  addSlideImage,
  addSlideTextBox,
  duplicateSlide,
  findSlideLayout,
  findSlidePlaceholder,
  inches,
  loadPresentation,
  moveSlide,
  savePresentation,
  setShapeText,
} from '@office-kit/pptx';

// Layout names come from the template; list them with getSlideLayouts(pres).
const pres = await loadPresentation(await fetch('/template.pptx').then((r) => r.arrayBuffer()));

const titleLayout = findSlideLayout(pres, 'Title Slide')!;
const slide1 = addSlide(pres, { layout: titleLayout });
setShapeText(findSlidePlaceholder(slide1, 'ctrTitle')!, '@office-kit/pptx demo');
setShapeText(findSlidePlaceholder(slide1, 'subTitle')!, 'an OOXML library for TypeScript');

const blank = findSlideLayout(pres, 'Blank')!;
const slide2 = addSlide(pres, { layout: blank });
addSlideTextBox(slide2, {
  x: inches(1),
  y: inches(1),
  w: inches(8),
  h: inches(1),
  text: 'Free-form text box',
});
addSlideImage(slide2, imageBytes, { x: inches(1), y: inches(3), w: inches(3), h: inches(3) });

const dup = duplicateSlide(pres, slide2);
moveSlide(pres, dup, 0);

const out: Uint8Array = await savePresentation(pres);
```

## Add video, audio or an online video

```ts
import { addSlideMedia, getShapeMedia, inches } from '@office-kit/pptx';

const box = { x: inches(1), y: inches(1.5), w: inches(8), h: inches(4.5) };

// Embedded video / audio, from bytes. The container is detected from the bytes.
const clip = addSlideMedia(slide, {
  kind: 'video',
  data: mp4Bytes,
  poster: posterPngBytes,
  ...box,
});
addSlideMedia(slide, {
  kind: 'audio',
  data: mp3Bytes,
  x: inches(0.5),
  y: inches(6.5),
  w: inches(0.6),
  h: inches(0.6),
});

// Online video. YouTube watch / youtu.be / shorts URLs become the embed URL.
addSlideMedia(slide2, {
  kind: 'online',
  url: 'https://www.youtube.com/watch?v=dQw4w9WgXcQ',
  ...box,
});

const media = getShapeMedia(clip);
// { kind: 'video', partName: '/ppt/media/media1.mp4', contentType: 'video/mp4', bytes }
// an online video reads back as { kind: 'online', url }
```

The shape is an ordinary picture showing the poster frame, so `setShapeImage`
replaces the poster and `getShapeImageBytes` reads it. Without `poster` a neutral
play-button image is used. Containers detected from the bytes: mp4, m4v, mov,
webm, avi, wmv, mp3, wav, m4a, ogg, wma — pass `format` when the signature
check cannot tell which of those a file is. Identical clip bytes are stored once
per deck, and the clip survives `copyShape`, `duplicateSlide` and `importSlide`.
Whether a clip plays depends on the codecs of the application showing the deck.

## Replace an image in place

```ts
import {
  getShapeKind,
  getShapeName,
  getSlideShapes,
  getSlides,
  loadPresentation,
  savePresentation,
  setShapeImage,
} from '@office-kit/pptx';

const pres = await loadPresentation(templateBytes);
for (const slide of getSlides(pres)) {
  for (const shape of getSlideShapes(slide)) {
    if (getShapeKind(shape) === 'picture' && getShapeName(shape) === 'Logo') {
      setShapeImage(shape, newLogoBytes); // format auto-detected; geometry preserved
    }
  }
}
const out = await savePresentation(pres);
```

## Node convenience entry

```ts
import { loadPresentationFile, savePresentationToFile } from '@office-kit/pptx/node';

const pres = await loadPresentationFile('./template.pptx');
await savePresentationToFile(pres, './out.pptx');
```

## Charts

```ts
import {
  addSlideChart,
  getSlides,
  loadPresentation,
  savePresentation,
  inches,
} from '@office-kit/pptx';

const pres = await loadPresentation(templateBytes);
const slide = getSlides(pres)[0];
addSlideChart(slide!, {
  x: inches(0.5),
  y: inches(0.5),
  w: inches(8),
  h: inches(4.5),
  spec: {
    kind: 'column', // bar | column | line | pie | doughnut | area (combine per series with `chartKind`)
    categories: ['Q1', 'Q2', 'Q3', 'Q4'],
    series: [
      { name: 'Revenue', values: [120, 180, 240, 300] },
      { name: 'Cost', values: [80, 90, 130, 160] },
    ],
    title: 'FY26 plan',
  },
});

await savePresentation(pres);
```

The embedded xlsx that the reference desktop app requires for "Edit data" is generated
automatically. Inline `<c:strCache>` / `<c:numCache>` caches mean the
chart renders without opening the workbook.

## Animations

```ts
import { setShapeAnimation, getSlideShapes, getSlides } from '@office-kit/pptx';

const slide = getSlides(pres)[0]!;
const shape = getSlideShapes(slide)[0]!;
setShapeAnimation(shape, { effect: 'fadeIn', durationMs: 800 });
setShapeAnimation(shape, { effect: 'flyIn', direction: 'topLeft', start: 'afterPrevious' });
setShapeAnimation(shape, { effect: 'shapeOut', shape: 'diamond', inOut: 'out' });
```

All 95 presets of the reference desktop app's Entrance (35), Emphasis (24) and Exit (36)
galleries are written exactly as the reference desktop app writes them: the same preset
numbers, behaviours, default duration and build entry. Entrances end in `In`
and exits in `Out` (`flyIn` / `flyOut`, `basicZoomIn`, `growTurnIn` /
`shrinkTurnOut`, `creditsIn`, …), except `appear` / `disappear`; emphasis
effects have plain names (`spin`, `pulse`, `darken`, `fillColor`, `wave`, …).
`zoomIn` / `zoomOut` are the Subtle gallery's Zoom (preset 53), and
`basicZoomIn` / `basicZoomOut` are Basic Zoom (preset 23).

Options are the ones the reference desktop app's Effect Options offer: `direction` for `fly…`
(eight), `wipe…` / `peek…` (four edges) and `strips…` (four corners);
`orientation` for `blinds…`, `checkerboard…`, `randomBars…`; `orientation` and
`inOut` for `split…`; `shape` and `inOut` for `shape…`; `spokes` for `wheel…`;
`spinDirection` and `spinDegrees` for `spin`; `scaleDirection` and
`scalePercent` for `growShrink`; `transparencyPercent` for `transparency`; and
`color` (a theme slot or `#RRGGBB`, optionally with colour transforms) for the
colour emphasis effects. `getSlideAnimations` reads every option back.
`durationMs` rescales every behaviour of the effect together, the way
the reference desktop app's Duration box does; `updateSlideAnimation` with a new `effect`
gives it that preset's default duration unless the patch states one. `build` is the Sequence option for text:
`'asOneObject'` (the default), `'allAtOnce'` or `'byParagraph'`.

## Transitions

```ts
import { getSlides, setSlideTransition } from '@office-kit/pptx';

const slide = getSlides(pres)[0]!;
setSlideTransition(slide, { effect: 'push', direction: 'u', durationMs: 1000 });
setSlideTransition(slide, { effect: 'vortex', direction: 'r' }); // a 2010+ extension effect
setSlideTransition(slide, { effect: 'prstTrans', preset: 'curtains' });
setSlideTransition(slide, { effect: 'morph', morphOption: 'byWord' });
```

The ECMA-376 effects are written as `<p:…>` elements. The 2010+ extension
effects (`vortex`, `ripple`, `honeycomb`, `prism`, `doors`, `window`, `ferris`,
`gallery`, `conveyor`, `pan`, `glitter`, `warp`, `flythrough`, `flash`,
`shred`, `reveal`, `switch`, `flip`, `wheelReverse`), the `prstTrans` presets
and `morph` are written the way the reference desktop app writes them: inside
`mc:AlternateContent`, with a `<p:fade/>` fallback for readers that do not
know them. Their options are `pattern`, `isContent`, `isInverted`,
`hasBounce`, `preset`, `invertX`, `invertY` and `morphOption`.

## Comments

```ts
import { addSlideComment, getSlides } from '@office-kit/pptx';

const slide = getSlides(pres)[0]!;
addSlideComment(slide, {
  author: { name: 'Reviewer A' },
  text: 'Punch up the numbers here.',
  position: { x: 1_000_000, y: 1_000_000 }, // optional EMU coords
});
```

## Gradient fills

```ts
import { setShapeGradientFill } from '@office-kit/pptx';

setShapeGradientFill(shape, {
  stops: [
    { offset: 0, color: '#FF0000' },
    { offset: 1, color: '#0000FF' },
  ],
  angleDeg: 90, // top → bottom
});
```

## Validation

```ts
import { validatePresentation } from '@office-kit/pptx';

const issues = validatePresentation(pres);
for (const i of issues) console.error(i.severity, i.message);
// Catches missing rels, dangling slide ids, layouts without masters, etc.
```

## Copy formatted text between shapes

`setShapeParagraphs` accepts either paragraph specifications or an existing text
shape. Copying from a shape retains paragraph properties, run formatting, complete
fields and hyperlink relationships, including across presentations:

```ts
import { setShapeParagraphs } from '@office-kit/pptx';

setShapeParagraphs(destination, { source });
setShapeParagraphs(destination, { source, range: { start: 6, end: 12 } });
// Append whole paragraphs without flattening formatting, fields or hyperlinks.
setShapeParagraphs(destination, { sources: [destination, source] });
// Reorder ranges into one text body, retaining their paragraph formatting.
setShapeParagraphs(destination, {
  source,
  ranges: [
    { start: 6, end: 12 },
    { start: 0, end: 5 },
  ],
});
setShapeParagraphs([first, second], {
  source,
  ranges: [
    { start: 0, end: 5 },
    { start: 6, end: 12 },
  ],
});
```

Ranges use UTF-16 offsets with an exclusive end, including one character per
paragraph separator. A partially selected field becomes literal text. The
source stays unchanged unless it is also a destination; each destination retains
its text-body settings and list styles. All batch ranges are read before any
destination text changes. `getShapeParagraphElements(shape)` reads all paragraphs
in one pass; passing an index reads one paragraph.

## Equations

A paragraph run can be an equation: a tree of math nodes (fractions, scripts,
radicals, n-ary operators, delimiters, matrices, accents, functions, limits).
LaTeX conversion is left to the caller.

```ts
import { setShapeParagraphs } from '@office-kit/pptx';

const t = (text: string) => ({ kind: 'text', text }) as const;
setShapeParagraphs(shape, [
  {
    runs: [
      { text: 'Logistic: ' },
      {
        equation: [
          t('σ(z)='),
          {
            kind: 'fraction',
            numerator: [t('1')],
            denominator: [t('1+'), { kind: 'superscript', base: [t('e')], sup: [t('−z')] }],
          },
        ],
      },
    ],
  },
  {
    runs: [
      {
        equation: [
          t('A='),
          {
            kind: 'delimiter',
            items: [
              [
                {
                  kind: 'matrix',
                  rows: [
                    [[t('a')], [t('b')]],
                    [[t('c')], [t('d')]],
                  ],
                },
              ],
            ],
          },
        ],
        display: true,
      },
    ],
  },
]);
```

The equation is written as a native, editable `<a14:m>` inside
`mc:AlternateContent`, with the equation's linear text (`σ(z)=1/(1+e^(−z))`) as
the fallback that apps without equation support show. `getShapeParagraphElements`
reads it back as a `math` element, and `@office-kit/pptx-preview` draws it.

The desktop app saves a shape holding an equation differently: the whole shape
sits in `mc:AlternateContent`, with a picture of it as the fallback.
`getSlideShapes` returns the shape from the equation branch, so its text and
equations read and edit as usual, and removing, reordering, grouping or copying
it moves the wrapper too. Text and format edits change only that branch, so an
app that shows the fallback keeps showing the old picture.

To create several destination slides, use `addSlideAt(pres, index, [{ layout },
{ layout }])`. It returns the new slides in insertion order, with existing slide
handles preserved. Every layout must belong to the presentation.

## API surface (current state)

Each row lists the free-function entry points. Read/write pairs are
shown together.

| Capability                                                            | API                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| --------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Load / save                                                           | `loadPresentation(input)`, `savePresentation(pres)`, `loadPresentationFile(path)` (node), `savePresentationToFile(pres, path)` (node)                                                                                                                                                                                                                                                                                                                                                                                               |
| Create                                                                | `createPresentation({ size?: '16:9' \| '4:3' })` — blank deck with master + theme + `Blank` / `Title Slide` / `Title and Content` layouts                                                                                                                                                                                                                                                                                                                                                                                           |
| Slide CRUD                                                            | `getSlides`, `getSlideAt`, `getSlideIndex`, `addSlide`, `removeSlide`, `moveSlide`, `duplicateSlide`, `clearSlideShapes`                                                                                                                                                                                                                                                                                                                                                                                                            |
| Slide layout                                                          | `getSlideLayouts`, `findSlideLayout` (by name — case-sensitive, exact; pass a `RegExp` for case-insensitive), `findSlideLayoutByType` (by locale-stable `type` token — preferred), `getSlideLayout(slide)`, `setSlideLayout(slide, layout)`, `getSlideLayoutName`, `getSlideLayoutType`                                                                                                                                                                                                                                             |
| Slide masters                                                         | `getSlideMasterPartNames`, `getSlideMasterLayouts`, `getSlideMasterPlaceholders`, `getSlideMasterName` / `setSlideMasterName`, `isSlideMasterPreserved` / `setSlideMasterPreserved`, `addSlideMaster` / `removeSlideMaster`, `addSlideLayout` / `removeSlideLayout`, `setSlideMasterPlaceholderIncluded`, `getSlideLayoutPlaceholders`, `addSlideLayoutPlaceholder`, `setSlideLayoutTitleIncluded`, `setSlideLayoutFootersIncluded`, `setSlideLayoutBackgroundGraphicsHidden` — removal refuses masters and layouts that slides use |
| Notes and handout masters                                             | `getNotesMasterPlaceholders` / `setNotesMasterPlaceholderIncluded`, `getHandoutMasterPlaceholders` / `setHandoutMasterPlaceholderIncluded` (the first edit writes the reference desktop app's default master), `getNotesPageSize` / `setNotesPageOrientation`, `getHandoutSlidesPerPage` / `setHandoutSlidesPerPage`                                                                                                                                                                                                                |
| Slide metadata                                                        | `getSlideTitle` / `setSlideTitle`, `getSlideSize` / `setSlideSize`, `isSlideHidden` / `setSlideHidden`, `getSlideText`                                                                                                                                                                                                                                                                                                                                                                                                              |
| Slide sections                                                        | `getSlideSections`, `setSlideSections` (p14 sectionLst)                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Placeholders                                                          | `findSlidePlaceholder(slide, 'title' \| 'body' \| ...)`                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| `addSlidePlaceholder(slide, type, { source?: 'layout' \| 'master' })` | Restore one missing layout placeholder, or explicitly inherit from the master without changing layouts.                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Token / text replace                                                  | `replaceTokensInPresentation`, `replaceTokensInSlide`, `replaceTextInPresentation`, `replaceTextInSlide`                                                                                                                                                                                                                                                                                                                                                                                                                            |
| Background                                                            | `getSlideBackground` / `setSlideBackground` / `clearSlideBackground`                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| Notes                                                                 | `getSlideNotes` / `setSlideNotes`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Transitions                                                           | `getSlideTransition` / `setSlideTransition` / `clearSlideTransition`                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| Animations                                                            | `getShapeAnimation` / `setShapeAnimation` (entrance / exit / emphasis presets), `clearSlideAnimations`                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Comments                                                              | `addSlideComment`, `getSlideComments`, `removeSlideComment`, `getCommentAuthors`, `getCommentText` / `getCommentAuthor` / `getCommentPosition`                                                                                                                                                                                                                                                                                                                                                                                      |
| Shape authoring                                                       | `addSlideTextBox`, `addSlideShape`, `addSlideLine`, `addSlideTable`, `addSlideImage`, `addSlideMedia`, `addSlideChart`                                                                                                                                                                                                                                                                                                                                                                                                              |
| Shape lookup                                                          | `findShapeByName`, `findShapesByName`, `findShapesByKind`, `findShapeInPresentation`, `getAllShapes`, `getSlideShapes`                                                                                                                                                                                                                                                                                                                                                                                                              |
| Shape text                                                            | `setShapeText`, `setShapeParagraphs`, `setShapeBulletStyle`, `setShapeAlignment`, `setShapeTextFormat`, `setShapeHyperlink` / `getShapeHyperlink`                                                                                                                                                                                                                                                                                                                                                                                   |
| Per-paragraph                                                         | `setParagraphAlignment` / `getParagraphAlignment`, `setParagraphLevel` / `getParagraphLevel`, `setParagraphBullet` / `getParagraphBullet`, `setParagraphSpacing` / `getParagraphSpacing`, `setParagraphLineSpacing` / `getParagraphLineSpacing`, `getParagraphEndFormat`                                                                                                                                                                                                                                                            |
| Per-run text                                                          | `setShapeRunText` / `getShapeRunText`, `setShapeRunFormat` / `getShapeRunFormat`, `getShapeParagraphCount`, `getShapeRunCount`                                                                                                                                                                                                                                                                                                                                                                                                      |
| Text frame                                                            | `setShapeTextAnchor` / `getShapeTextAnchor`, `setShapeTextMargins` / `getShapeTextMargins`                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Fill                                                                  | `setShapeFill` / `getShapeFill`, `setShapeGradientFill`, `setShapePatternFill`, `setShapeImageFill`, `setShapeNoFill`, `clearShapeFill`                                                                                                                                                                                                                                                                                                                                                                                             |
| Stroke                                                                | `setShapeStroke` / `getShapeStroke` (solid color or gradient `fill`; `getShapeStrokeGradient`), `setShapeStrokeDash` / `getShapeStrokeDash`, `setShapeStrokeArrow` / `getShapeStrokeArrow`, `setShapeStrokeSketch` / `getShapeStrokeSketch` (sketched lines: `curved` / `freehand` / `scribble`), `…NoStroke`                                                                                                                                                                                                                       |
| Effects                                                               | `setShapeShadow` / `setShapeGlow` / `getShapeEffect`, `clearShapeEffects`                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Geometry                                                              | `setShapePosition`, `setShapeSize`, `setShapeRotation`, `setShapeFlip`, `setShapeBounds` / `getShapeBounds`                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Pictures                                                              | `setShapeImage`, `setShapeImageCrop` / `getShapeImageCrop`, `setShapeImageOpacity` / `getShapeImageOpacity`, `setShapeImageBrightness`, `…Contrast`, `getShapeImageArtisticEffect`, `setShapePictureStyle` / `getShapePictureStyle` (the reference desktop app's 28 built-in picture styles, `BUILTIN_PICTURE_STYLES`), `setShapeImageCompressionState` / `getShapeImageCompressionState`                                                                                                                                           |
| Z-order                                                               | `bringShapeToFront`, `sendShapeToBack`, `bringShapeForward`, `sendShapeBackward`, `getShapeZIndex`, `setShapeZIndex`                                                                                                                                                                                                                                                                                                                                                                                                                |
| Click actions                                                         | `setShapeClickAction` / `getShapeClickAction` (`url` / `slide` / `nextSlide` / `prevSlide` / `firstSlide` / `lastSlide`)                                                                                                                                                                                                                                                                                                                                                                                                            |
| Shape removal                                                         | `removeShape`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Tables                                                                | `getTableCell` / `getTableCells`, `setTableCellText` / `getTableCellText`, `setTableCellParagraphs` / `getTableCellParagraphs`, `setTableCellFill` / `clearTableCellFill`, `setTableCellAlignment`, `setTableCellTextFormat`, `insertTableRow` / `removeTableRow`, `insertTableColumn` / `removeTableColumn`, `mergeTableCells` / `getTableCellSpan`                                                                                                                                                                                |
| Table styles                                                          | `setTableStyleId` (a GUID or a built-in name from `BUILTIN_TABLE_STYLES`; writes the reference desktop app's definition to `tableStyles.xml`) / `getTableStyleId`, `setTableStyleFlags` / `getTableStyleFlags`, `getTableCellAppearanceEffective`, `getTableBackgroundEffective`                                                                                                                                                                                                                                                    |
| Charts                                                                | `addSlideChart`, `getSlideCharts`, `setChartSpec` — kinds: `bar`, `column`, `line`, `pie`, `doughnut`, `area`; axis tick labels via `categoryAxisTickLabelPos` / `valueAxisTickLabelPos` / `secondaryValueAxis.tickLabelPos`; axis line / gridline widths via `valueAxisLineWidthEmu`, `valueAxisMajorGridlineWidthEmu` and their category / secondary-axis mirrors; series `lineColor` / `markerColor` / `markerLineColor`; `dataLabels.showLeaderLines`                                                                           |
| Theme                                                                 | `getPresentationTheme` / `setPresentationTheme` — color scheme (`accent1`..`accent6`, `dark1`, `light1`, `hyperlink`, ...); `getPresentationFonts` / `setPresentationFonts` — major / minor Latin, East Asian, and complex-script faces                                                                                                                                                                                                                                                                                             |
| Groups                                                                | `groupShapes`, `ungroupShapes`, `getGroupChildren`, `getGroupTransform`                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Text autofit                                                          | `setShapeTextAutoFit` / `getShapeTextAutoFit`, `getShapeTextAutoFitParams`                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Text 3-D (text-art bevels)                                            | `setShapeText3D` / `getShapeText3D` (`getTableCellText3D` for cells) — `<a:scene3d>` camera and light rig, `<a:sp3d>` top bevel, extrusion, material, contour color; `setShapeTextFlat` / `getShapeTextFlat` (Keep text flat)                                                                                                                                                                                                                                                                                                       |
| Preset adjustments                                                    | `setShapeAdjustValues`; `getShapeCustomGeometry` (custom geometry is read-only)                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Document properties                                                   | `getCoreProperties` / `setCoreProperties`, `touchModified`, `getThumbnail` / `setThumbnail` / `removeThumbnail`                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Package inspection                                                    | `listPackageParts`, `readPackagePart`, `getMediaParts`, `getOrphanMediaPartNames`, `getPackageSize`, `compactPackage`                                                                                                                                                                                                                                                                                                                                                                                                               |
| Validation                                                            | `validatePresentation(pres)` — invariant checks, returns `ValidationIssue[]`                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Text review                                                           | `getPresentationTextReview(pres, { mode?: 'talk' \| 'document', full? })` — headline track, `[要確認]` markers and Japanese wording flags as plain text (the skill's `deck-text.mjs` output)                                                                                                                                                                                                                                                                                                                                        |
| Units                                                                 | `inches(n)`, `cm(n)`, `mm(n)`, `pt(n)`, `emu(n)` — return branded `Emu` numbers                                                                                                                                                                                                                                                                                                                                                                                                                                                     |

`setParagraphLevel` also accepts a UTF-16 text range and a relative level change,
so a selection can be indented in one update without rebuilding its text or links:

```ts
setParagraphLevel(shape, { start: 0, end: 24 }, { offset: 1 });
const levels = getParagraphLevel(shape, { start: 0, end: 24 });
```

The end offset is exclusive; a collapsed range selects the caret's paragraph.
Relative levels clamp to 0–8. Passing a paragraph index and an absolute level
continues to edit that single paragraph.

## Outline view state

`getCollapsedOutlineSlides(presentation)` returns collapsed slides in deck order.
Use `setSlideOutlineCollapsed(slide, true)` to hide a slide's body in the reference desktop app's
outline view, or `false` to expand it. The setting survives a save/load round trip
without changing the slide's text. Pass an array of slides to update a selection
or the whole deck in one operation:

```ts
setSlideOutlineCollapsed(getSlides(presentation)[0]!, true);
const collapsedSlides = getCollapsedOutlineSlides(presentation);
setSlideOutlineCollapsed(getSlides(presentation), false);
```

## Ordered shape batches

`setShapeZIndex(shape, index)` moves one object among its siblings. Pass an array
instead to insert a contiguous batch in the supplied back-to-front order:
`setShapeZIndex([third, first], 0)`. Shapes must share a parent container; duplicate
handles and mixed containers are rejected before mutation. Non-shape XML and
unselected siblings are preserved.

Text formats (`TextFormat`, including a paragraph's `endFormat`) cover the Latin, East Asian and complex-script typefaces (`font`, `fontEastAsian`, `fontComplexScript` — `<a:latin>`, `<a:ea>`, `<a:cs>`). Each is authored and read on its own; setting one leaves the others as they were. Chart labels carry the Latin / East Asian pair and the complex-script slot on `ChartTextStyle`: `font` fills `<a:latin>` and `<a:ea>`, `fontComplexScript` fills `<a:cs>`, and neither implies the other. Rebuilding a typeface writes the `typeface` attribute only, so any `pitchFamily` / `charset` the source file carried on that element is dropped.

A run's colors take the reference desktop app's theme tints the way gradient stops do: `colorTransforms` beside `color`, and inside `outline`, `shadow`, `innerShadow` and `glow`, writes `<a:lumMod>`, `<a:lumOff>`, `<a:tint>`, ... as children of that color, so `{ color: 'accent2', colorTransforms: [{ kind: 'lumMod', value: 0.4 }, { kind: 'lumOff', value: 0.6 }] }` stays linked to the theme. `getShapeRunFormat` reports them beside the unresolved color; the effective readers resolve them into `#RRGGBB` instead.

Runs that name no face fall back to the theme's font scheme, which is also where a per-script list (`<a:font script="Thai" typeface="Cordia New"/>` and 46 siblings) lives. `createPresentation`'s blank deck carries the reference desktop app's own default list in both `majorFont` and `minorFont`.

Authored XML text and attribute values must contain only XML 1.0 characters. Illegal C0 controls (except tab, LF, and CR), U+FFFE, U+FFFF, and unpaired UTF-16 surrogates throw an error identifying the code point. Remove these characters before authoring; valid supplementary characters such as emoji are preserved.

Object geometry can be locked like the reference desktop app's Selection Pane:

```ts
import { isShapeLocked, setShapeLocked } from '@office-kit/pptx';

setShapeLocked(shape, true);
console.log(isShapeLocked(shape)); // true
setShapeLocked([shape, anotherShape], false);
```

Locks leave text editable and preserve unrelated drawing constraints. Group children
keep independent locks; include descendants when locking every object. These APIs
write drawing restrictions for editing applications; programmatic geometry setters
remain available.
