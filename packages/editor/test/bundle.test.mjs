// What a host's bundler puts in the editor's first download. Run
// `pnpm --filter @office-kit/pptx-editor... build` first: it reads dist/.
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import { build } from 'esbuild';

const { metafile, outputFiles } = await build({
  entryPoints: { editor: fileURLToPath(new URL('../dist/index.js', import.meta.url)) },
  bundle: true,
  minify: true,
  splitting: true,
  format: 'esm',
  charset: 'utf8',
  platform: 'browser',
  target: 'es2022',
  external: ['@office-kit/*'],
  outdir: 'out',
  write: false,
  metafile: true,
});

const nameOf = (path) => path.split('/').at(-1);
const outputs = new Map(
  Object.entries(metafile.outputs).map(([path, output]) => [nameOf(path), output]),
);
const first = new Set(['editor.js']);
for (const name of first)
  for (const { path, kind, external } of outputs.get(name).imports)
    if (kind === 'import-statement' && !external) first.add(nameOf(path));

const text = (included) =>
  outputFiles
    .filter(({ path }) => first.has(nameOf(path)) === included)
    .map((file) => file.text)
    .join('\n');

// One string from each part that loads later.
const LATER = {
  'the Japanese texts': '文字種の変換',
  'the right pane': 'Compound type',
  'the dialogs': 'The presentation changed. Reopen Set Up Show.',
  'the ribbon tabs behind Home': 'Transition to This Slide',
  'the agent tools': 'that picks a layout automatically',
};

test('the first download leaves out what is not on screen yet', () => {
  const [now, later] = [text(true), text(false)];
  for (const [part, marker] of Object.entries(LATER)) {
    assert.ok(later.includes(marker), `${part} are in no later chunk`);
    assert.ok(!now.includes(marker), `${part} are in the first chunk`);
  }
});

test('Svelte ships without its development checks', () => {
  assert.doesNotMatch(text(true) + text(false), /\[svelte\] |NODE_ENV/);
});
