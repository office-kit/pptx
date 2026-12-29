import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import { build, transform } from 'esbuild';
import { compileModule } from 'svelte/compiler';

const result = await build({
  entryPoints: [fileURLToPath(new URL('../src/core/lazy.svelte.ts', import.meta.url))],
  bundle: true,
  write: false,
  platform: 'node',
  format: 'esm',
  plugins: [
    {
      name: 'editor-runes',
      setup(builder) {
        builder.onLoad({ filter: /\.svelte\.ts$/ }, async ({ path }) => {
          const source = await transform(await readFile(path, 'utf8'), { loader: 'ts' });
          return {
            contents: compileModule(source.code, { filename: path, generate: 'client' }).js.code,
          };
        });
      },
    },
  ],
});
const { lazyModule } = await import(
  `data:text/javascript;base64,${Buffer.from(result.outputFiles[0].text).toString('base64')}`
);

const settle = () => new Promise((resolve) => setTimeout(resolve));

/** A module whose first `failures` loads are rejected. */
function flaky(failures) {
  const errors = [];
  let loads = 0;
  const module = lazyModule(
    async () => {
      loads += 1;
      if (loads <= failures) throw new Error(`load ${loads}`);
      return 'loaded';
    },
    (error) => errors.push(error.message),
  );
  return { module, errors, loads: () => loads };
}

test('a preloaded part is there on the first read and loads once', async () => {
  const { module, loads } = flaky(0);
  module.preload();
  await settle();
  assert.equal(module.current, 'loaded');
  assert.equal(loads(), 1);
});

test('a failed load is reported once and tried again on the next read', async () => {
  const { module, errors } = flaky(1);
  assert.equal(module.current, undefined);
  assert.equal(module.current, undefined);
  await settle();
  assert.deepEqual(errors, ['load 1']);
  assert.equal(module.current, undefined);
  await settle();
  assert.equal(module.current, 'loaded');
  assert.deepEqual(errors, ['load 1']);
});

test('a failed preload stays silent', async () => {
  const { module, errors } = flaky(1);
  module.preload();
  await settle();
  assert.deepEqual(errors, []);
  assert.equal(module.current, undefined);
  await settle();
  assert.equal(module.current, 'loaded');
});
