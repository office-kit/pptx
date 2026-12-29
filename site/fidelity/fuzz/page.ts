// The browser half of the comparison. It renders each slide with the built
// packages, as the editor does, draws the SVG on a canvas,
// measures it against the reference raster cell by cell, and posts both back.
//
// Drawing the SVG as an image keeps the harness free of a screenshot tool:
// any browser that opens the page runs the comparison with the fonts and text
// engine a viewer of the preview would get.

import type { getSlides, loadPresentation } from '@office-kit/pptx';
import type { renderSlideToSvg } from '@office-kit/pptx-preview';

export interface PageCell {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

/** What the page imports from the built packages. */
interface Renderer {
  readonly loadPresentation: typeof loadPresentation;
  readonly getSlides: typeof getSlides;
  readonly renderSlideToSvg: typeof renderSlideToSvg;
}

export interface PageJob {
  readonly number: number;
  readonly cells: ReadonlyArray<PageCell>;
}

export interface CellMetric {
  readonly score: number;
  readonly shiftX: number;
  readonly shiftY: number;
}

export interface PageResult {
  readonly number: number;
  readonly metrics: ReadonlyArray<CellMetric>;
  readonly png: string;
}

// Serialized into the page with toString(), so it can only use its arguments
// and browser globals.
const compareInPage = async (
  { loadPresentation, getSlides, renderSlideToSvg }: Renderer,
  jobs: ReadonlyArray<PageJob>,
  raster: { width: number; height: number },
): Promise<void> => {
  const TOLERANCE = 24;
  const PARALLEL = 4;

  const draw = (image: HTMLImageElement, filter: string): CanvasRenderingContext2D => {
    const canvas = document.createElement('canvas');
    canvas.width = raster.width;
    canvas.height = raster.height;
    const context = canvas.getContext('2d', { willReadFrequently: true })!;
    context.fillStyle = '#fff';
    context.fillRect(0, 0, raster.width, raster.height);
    context.filter = filter;
    context.drawImage(image, 0, 0, raster.width, raster.height);
    return context;
  };
  const load = async (src: string): Promise<HTMLImageElement> => {
    const image = new Image();
    image.src = src;
    await image.decode();
    return image;
  };
  const measure = (a: Uint8ClampedArray, b: Uint8ClampedArray, w: number): CellMetric => {
    let mismatch = 0;
    let ink = 0;
    const sumA = { x: 0, y: 0, ink: 0 };
    const sumB = { x: 0, y: 0, ink: 0 };
    for (let i = 0; i < a.length; i += 4) {
      let delta = 0;
      let inkA = 0;
      let inkB = 0;
      for (let c = i; c < i + 3; c++) {
        delta = Math.max(delta, Math.abs(a[c]! - b[c]!));
        inkA = Math.max(inkA, 255 - a[c]!);
        inkB = Math.max(inkB, 255 - b[c]!);
      }
      mismatch += Math.max(0, delta - TOLERANCE);
      ink += Math.max(inkA, inkB);
      const x = (i / 4) % w;
      const y = Math.floor(i / 4 / w);
      sumA.x += inkA * x;
      sumA.y += inkA * y;
      sumA.ink += inkA;
      sumB.x += inkB * x;
      sumB.y += inkB * y;
      sumB.ink += inkB;
    }
    const comparable = sumA.ink > 0 && sumB.ink > 0;
    return {
      score: ink === 0 ? 0 : mismatch / ink,
      shiftX: comparable ? sumB.x / sumB.ink - sumA.x / sumA.ink : 0,
      shiftY: comparable ? sumB.y / sumB.ink - sumA.y / sumA.ink : 0,
    };
  };

  // An SVG drawn as an image sees none of the page's fonts, so it carries them.
  let fontCss = await (await fetch('/fonts.css')).text();
  for (const [reference, path] of fontCss.matchAll(/url\('\.(.+?)'\)/g)) {
    const bytes = new Uint8Array(await (await fetch(path!)).arrayBuffer());
    let binary = '';
    for (const byte of bytes) binary += String.fromCharCode(byte);
    fontCss = fontCss.replace(reference, `url(data:font/ttf;base64,${btoa(binary)})`);
  }
  // Charts and text warps are laid out from widths measured in this page.
  const sheet = document.head.appendChild(document.createElement('style'));
  sheet.textContent = fontCss;
  await Promise.all([...document.fonts].map((face) => face.load()));

  const pres = await loadPresentation(await (await fetch('/deck')).arrayBuffer());
  const slides = getSlides(pres);

  const queue = [...jobs];
  const worker = async (): Promise<void> => {
    for (let job = queue.shift(); job !== undefined; job = queue.shift()) {
      const svg = renderSlideToSvg(pres, slides[job.number - 1]!).replace(
        /<svg [^>]*>/,
        (open) => `${open}<style>${fontCss}</style>`,
      );
      // A data URL keeps a canvas with <foreignObject> readable; a blob URL taints it.
      const [ours, reference] = await Promise.all([
        load(`data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`),
        load(`/reference/${job.number}`),
      ]);
      // The blur keeps anti-aliasing differences from counting as mismatches.
      const [blurredOurs, blurredReference] = [
        draw(ours, 'blur(1px)'),
        draw(reference, 'blur(1px)'),
      ];
      const metrics = job.cells.map(({ x, y, w, h }) =>
        measure(
          blurredReference.getImageData(x, y, w, h).data,
          blurredOurs.getImageData(x, y, w, h).data,
          w,
        ),
      );
      const png = draw(ours, 'none').canvas.toDataURL('image/png').split(',')[1]!;
      const result: PageResult = { number: job.number, metrics, png };
      await fetch('/result', { method: 'POST', body: JSON.stringify(result) });
      document.body.textContent = `slide ${job.number} done, ${queue.length} left`;
    }
  };
  await Promise.all(Array.from({ length: PARALLEL }, worker));
  await fetch('/done', { method: 'POST' });
  document.title = 'done';
  document.body.textContent = 'done';
};

export const comparisonPage = (
  jobs: ReadonlyArray<PageJob>,
  raster: { readonly width: number; readonly height: number },
  imports: Readonly<Record<string, string>>,
): string =>
  `<!doctype html><meta charset="utf-8"><title>running</title>
<script type="importmap">{"imports":${JSON.stringify(imports)}}</script><body>starting</body>
<script type="module">
import { getSlides, loadPresentation } from '@office-kit/pptx';
import { renderSlideToSvg } from '@office-kit/pptx-preview';
(${compareInPage.toString()})({ loadPresentation, getSlides, renderSlideToSvg }, ${JSON.stringify(jobs)}, ${JSON.stringify(raster)})
  .catch((error) => { document.title = 'failed'; document.body.textContent = String(error?.stack ?? error); });
</script>`;
