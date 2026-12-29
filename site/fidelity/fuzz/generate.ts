// Writes a deck of randomized cases plus a manifest that says which slide cell
// holds which case.
//
//   node fidelity/fuzz/generate.ts --out <dir> [--seed 1] [--family text-wrap]

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { parseArgs } from 'node:util';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  addBlankSlide,
  addSlideChart,
  addSlideImage,
  createPresentation,
  emu,
  getSlidePartName,
  savePresentation,
} from '@office-kit/pptx';
import { encodePng } from '../png.ts';
import { chartSpec } from './charts.ts';
import { FAMILIES, type CellRect } from './cases.ts';
import type { Manifest, ManifestSlide } from './manifest.ts';
import { createRng } from './rng.ts';

const SLIDE = { width: 12_192_000, height: 6_858_000 };
const CHART_COUNT = 48;
const CHART_GRID = { columns: 2, rows: 2 };

const { values: args } = parseArgs({
  options: {
    out: { type: 'string' },
    seed: { type: 'string', default: '1' },
    family: { type: 'string', multiple: true },
  },
});
if (args.out === undefined) throw new Error('--out <dir> is required');
const seed = Number(args.seed);
const wanted = (name: string): boolean => args.family === undefined || args.family.includes(name);

/** A picture whose orientation, crop and tone are all visible at a glance. */
const testPicture = (): Uint8Array => {
  const [width, height] = [240, 160];
  const data = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const checker = (Math.floor(x / 20) + Math.floor(y / 20)) % 2 === 0;
      const corner = x < 60 && y < 40;
      data.set(
        corner
          ? [220, 30, 30, 255]
          : [
              Math.round((x / width) * 255),
              Math.round((y / height) * 255),
              checker ? 200 : 90,
              255,
            ],
        (y * width + x) * 4,
      );
    }
  }
  return encodePng({ width, height, data });
};

const cellRect = (index: number, columns: number, rows: number): CellRect => {
  const [w, h] = [Math.floor(SLIDE.width / columns), Math.floor(SLIDE.height / rows)];
  return { x: (index % columns) * w, y: Math.floor(index / columns) * h, w, h };
};

const pres = createPresentation({ size: '16:9' });
const slides: ManifestSlide[] = [];
const shapeXmlByPart = new Map<string, string>();
const png = testPicture();

for (const [familyIndex, family] of FAMILIES.entries()) {
  if (!wanted(family.name)) continue;
  const perSlide = family.columns * family.rows;
  for (let start = 0; start < family.count; start += perSlide) {
    const slide = addBlankSlide(pres);
    if (family.name === 'picture') {
      // Placed off the slide: it only creates the relationship the cases use.
      addSlideImage(slide, png, {
        x: emu(-2_000_000),
        y: emu(0),
        w: emu(900_000),
        h: emu(600_000),
      });
    }
    // Ids below 1000 belong to whatever the authoring API put on the slide.
    let nextId = 1000;
    const cases = [];
    for (let i = start; i < Math.min(start + perSlide, family.count); i++) {
      const rect = cellRect(i - start, family.columns, family.rows);
      const rng = createRng(seed * 1_000_003 + familyIndex * 10_007 + i);
      const built = family.build({ rng, rect, id: () => nextId++, imageRelId: '@IMAGE@' }, i);
      cases.push({ ...built, rect });
    }
    shapeXmlByPart.set(
      getSlidePartName(slide).replace(/^\//, ''),
      cases.map((c) => c.xml).join(''),
    );
    slides.push({
      family: family.name,
      cells: cases.map(({ label, rect, xml }) => ({ label, rect, xml })),
    });
  }
}

if (wanted('chart')) {
  const perSlide = CHART_GRID.columns * CHART_GRID.rows;
  for (let start = 0; start < CHART_COUNT; start += perSlide) {
    const slide = addBlankSlide(pres);
    const cells = [];
    for (let i = start; i < start + perSlide; i++) {
      const rect = cellRect(i - start, CHART_GRID.columns, CHART_GRID.rows);
      const { label, spec } = chartSpec(createRng(seed * 1_000_003 + 900_001 + i), i);
      const margin = 150_000;
      addSlideChart(slide, {
        x: emu(rect.x + margin),
        y: emu(rect.y + margin),
        w: emu(rect.w - margin * 2),
        h: emu(rect.h - margin * 2),
        spec,
      });
      cells.push({ label, rect, xml: '' });
    }
    slides.push({ family: 'chart', cells });
  }
}

const files = unzipSync(await savePresentation(pres));
for (const [part, xml] of shapeXmlByPart) {
  const source = strFromU8(files[part]!);
  const imageRelId = /r:embed="([^"]+)"/.exec(source)?.[1] ?? '';
  files[part] = strToU8(
    source.replace('</p:spTree>', () => `${xml.replaceAll('@IMAGE@', imageRelId)}</p:spTree>`),
  );
}

mkdirSync(args.out, { recursive: true });
writeFileSync(join(args.out, 'fuzz.pptx'), zipSync(files));
const manifest: Manifest = { seed, slide: SLIDE, slides };
writeFileSync(join(args.out, 'manifest.json'), JSON.stringify(manifest));
console.log(
  `${slides.length} slides, ${slides.reduce((n, s) => n + s.cells.length, 0)} cases → ${join(args.out, 'fuzz.pptx')}`,
);
