// Compares our browser preview of a fuzz deck with the reference app's PDF
// export, cell by cell, and writes a report that lists the worst cells first.
//
//   node fidelity/fuzz/compare.ts --dir <dir> [--family line] [--slides 1,2] [--watch]
//
// <dir> holds the output of generate.ts plus `reference.pdf`: `fuzz.pptx`
// exported to PDF from the reference app. The script serves a page; open the
// printed URL in a browser to run the comparison. With `--watch` the server
// stays up and every reload compares again with a freshly loaded renderer.

import { execFile } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer, type IncomingMessage } from 'node:http';
import { basename, join, resolve } from 'node:path';
import { parseArgs, promisify } from 'node:util';
import type { Manifest } from './manifest.ts';
import { comparisonPage, type PageJob, type PageResult } from './page.ts';
import { writeReport, type CellResult } from './report.ts';

const WIDTH = 1600;
const BAD_SCORE = 0.2;
const run = promisify(execFile);

const { values: args } = parseArgs({
  options: {
    dir: { type: 'string' },
    family: { type: 'string', multiple: true },
    slides: { type: 'string' },
    port: { type: 'string', default: '4179' },
    watch: { type: 'boolean', default: false },
  },
});
if (args.dir === undefined) throw new Error('--dir <dir> is required');
const dir = resolve(args.dir);
const manifest = JSON.parse(readFileSync(join(dir, 'manifest.json'), 'utf8')) as Manifest;
const raster = {
  width: WIDTH,
  height: Math.round((WIDTH * manifest.slide.height) / manifest.slide.width),
};
const only = args.slides?.split(',').map(Number);
const selected = new Map(
  manifest.slides
    .map((slide, i) => ({ ...slide, number: i + 1 }))
    .filter((s) => args.family === undefined || args.family.includes(s.family))
    .filter((s) => only === undefined || only.includes(s.number))
    .map((s) => [s.number, s]),
);
const scale = WIDTH / manifest.slide.width;
const jobs: PageJob[] = [...selected.values()].map((slide) => ({
  number: slide.number,
  cells: slide.cells.map(({ rect }) => ({
    x: Math.round(rect.x * scale),
    y: Math.round(rect.y * scale),
    w: Math.round(rect.w * scale),
    h: Math.round(rect.h * scale),
  })),
}));

const pngDir = join(dir, 'png');
mkdirSync(pngDir, { recursive: true });
const referencePng = (n: number): string => `reference-${n}.png`;
const oursPng = (n: number): string => `ours-${n}.png`;

const rasterizeReference = async (n: number): Promise<Uint8Array> => {
  const target = join(pngDir, referencePng(n));
  if (!existsSync(target)) {
    await run('pdftoppm', [
      ...['-f', String(n), '-l', String(n), '-singlefile', '-png'],
      ...['-scale-to-x', String(raster.width), '-scale-to-y', String(raster.height)],
      join(dir, 'reference.pdf'),
      target.replace(/\.png$/, ''),
    ]);
  }
  return readFileSync(target);
};

// The page runs the built packages, so with `--watch` a reload picks up a rebuild.
const repo = resolve(import.meta.dirname, '../../..');
const MODULES: Readonly<Record<string, string>> = {
  '/module/pptx/': join(repo, 'dist'),
  '/module/preview/': join(repo, 'packages/preview/dist'),
  '/module/fflate/': join(repo, 'node_modules/fflate/esm'),
};
const IMPORTS = {
  '@office-kit/pptx': '/module/pptx/index.js',
  '@office-kit/pptx-preview': '/module/preview/index.js',
  fflate: '/module/fflate/browser.js',
};

const readBody = async (request: IncomingMessage): Promise<string> => {
  const chunks: Buffer[] = [];
  for await (const chunk of request) chunks.push(chunk as Buffer);
  return Buffer.concat(chunks).toString('utf8');
};

const finish = (results: CellResult[]): void => {
  results.sort((a, b) => b.score - a.score);
  writeFileSync(join(dir, 'results.json'), JSON.stringify(results));
  writeReport(join(dir, 'report.html'), results, raster);
  const lines = [...Map.groupBy(results, (r) => r.family)].map(([family, cells]) => {
    const mean = cells.reduce((sum, c) => sum + c.score, 0) / cells.length;
    const bad = cells.filter((c) => c.score > BAD_SCORE).length;
    return `${family.padEnd(14)} mean ${mean.toFixed(3)}  worst ${cells[0]!.score.toFixed(3)}  over ${BAD_SCORE}: ${bad}/${cells.length}`;
  });
  writeFileSync(join(dir, 'summary.txt'), `${lines.join('\n')}\n`);
  console.log(`${lines.join('\n')}\nreport: ${join(dir, 'report.html')}`);
};

let results: CellResult[] = [];

const server = createServer((request, response) => {
  const handle = async (): Promise<void> => {
    const path = new URL(request.url ?? '/', 'http://localhost').pathname;
    const number = Number(path.split('/')[2]);
    const moduleRoot = Object.keys(MODULES).find((root) => path.startsWith(root));
    if (path === '/') {
      results = [];
      response.setHeader('content-type', 'text/html').end(comparisonPage(jobs, raster, IMPORTS));
    } else if (path === '/deck') {
      response.end(readFileSync(join(dir, 'fuzz.pptx')));
    } else if (path === '/fonts.css' || path.startsWith('/fonts/')) {
      response
        .setHeader('content-type', path.endsWith('.css') ? 'text/css' : 'font/ttf')
        .end(readFileSync(join(repo, 'packages/preview', path)));
    } else if (moduleRoot !== undefined) {
      response
        .setHeader('content-type', 'text/javascript')
        .setHeader('cache-control', 'no-store')
        .end(readFileSync(join(MODULES[moduleRoot]!, basename(path))));
    } else if (path.startsWith('/reference/')) {
      response.setHeader('content-type', 'image/png').end(await rasterizeReference(number));
    } else if (path === '/result') {
      const result = JSON.parse(await readBody(request)) as PageResult;
      const slide = selected.get(result.number)!;
      const job = jobs.find((j) => j.number === result.number)!;
      writeFileSync(join(pngDir, oursPng(result.number)), Buffer.from(result.png, 'base64'));
      for (const [i, metric] of result.metrics.entries()) {
        results.push({
          family: slide.family,
          slide: result.number,
          cell: i,
          label: slide.cells[i]!.label,
          rect: job.cells[i]!,
          reference: referencePng(result.number),
          ours: oursPng(result.number),
          ...metric,
        });
      }
      response.end();
    } else if (path === '/done') {
      finish(results);
      response.end();
      if (!args.watch) server.close(() => process.exit(0));
    } else if (path === '/report.html' || path.startsWith('/png/')) {
      response.end(readFileSync(join(dir, path)));
    } else {
      response.writeHead(404).end();
    }
  };
  handle().catch((error: unknown) => {
    console.error(error);
    response.writeHead(500).end(String(error));
  });
});
server.listen(Number(args.port), '127.0.0.1', () => {
  console.log(`Open http://127.0.0.1:${args.port}/ to compare ${selected.size} slides`);
});
