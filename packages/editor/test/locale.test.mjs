import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import { transform } from 'esbuild';
import { compileModule } from 'svelte/compiler';

const path = fileURLToPath(new URL('../src/i18n/i18n.svelte.ts', import.meta.url));
const source = (await transform(await readFile(path, 'utf8'), { loader: 'ts' })).code;
const IMPORT = 'import("./ja.ts")';
assert.ok(source.includes(IMPORT));
const code = compileModule(source.replace(IMPORT, 'globalThis.importJa()'), {
  filename: path,
  generate: 'client',
}).js.code.replaceAll(/(['"])(svelte\/[^'"]+)\1/g, (_, quote, id) =>
  JSON.stringify(import.meta.resolve(id)),
);

let copies = 0;
/** A fresh copy of the module, in English, whose Japanese texts load on demand. */
async function i18n() {
  const loads = [];
  globalThis.importJa = () => new Promise((resolve, reject) => loads.push({ resolve, reject }));
  const module = await import(
    `data:text/javascript;base64,${Buffer.from(`${code}\n// ${(copies += 1)}`).toString('base64')}`
  );
  await module.setLocale('en', false);
  return { ...module, loads };
}
const texts = { ja: { New: '新規' } };

test('the language switches only once its texts have loaded', async () => {
  const { setLocale, getLocale, t, loads } = await i18n();
  const switched = setLocale('ja', false);
  assert.deepEqual([getLocale(), t('New')], ['en', 'New']);
  loads[0].resolve(texts);
  await switched;
  assert.deepEqual([getLocale(), t('New')], ['ja', '新規']);
});

test('going back to English while the texts load keeps English', async () => {
  const { setLocale, getLocale, loads } = await i18n();
  const switched = setLocale('ja', false);
  await setLocale('en', false);
  loads[0].resolve(texts);
  await switched;
  assert.equal(getLocale(), 'en');
});

test('texts that fail to load leave English and are tried again', async (context) => {
  const { setLocale, getLocale, loads } = await i18n();
  const reported = [];
  globalThis.reportError = (error) => reported.push(error.message);
  context.after(() => delete globalThis.reportError);
  const failed = setLocale('ja', false);
  loads[0].reject(new Error('offline'));
  await failed;
  assert.equal(getLocale(), 'en');
  assert.deepEqual(reported, ['offline']);
  const switched = setLocale('ja', false);
  loads[1].resolve(texts);
  await switched;
  assert.equal(getLocale(), 'ja');
});
