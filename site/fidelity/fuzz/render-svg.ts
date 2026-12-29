// Prints `[slideNumber, svg]` pairs as JSON for the given deck.
//
//   node fidelity/fuzz/render-svg.ts deck.pptx 1,2,3

import { getSlides } from '@office-kit/pptx';
import { loadPresentationFile } from '@office-kit/pptx/node';
import { renderSlideToSvg } from '@office-kit/pptx-preview';

const [path, numbers] = process.argv.slice(2);
const pres = await loadPresentationFile(path!);
const slides = getSlides(pres);
process.stdout.write(
  JSON.stringify(
    numbers!
      .split(',')
      .map(Number)
      .map((n) => [n, renderSlideToSvg(pres, slides[n - 1]!)]),
  ),
);
