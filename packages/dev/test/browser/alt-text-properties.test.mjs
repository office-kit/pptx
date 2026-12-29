// Alt text and the document properties open on what the file already says.

import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import {
  addBlankSlide,
  addSlideTextBox,
  createPresentation,
  getCoreProperties,
  getShapeDescription,
  getSlides,
  getSlideShapes,
  inches,
  loadPresentation,
  savePresentation,
  setCoreProperties,
  setShapeDescription,
} from '@office-kit/pptx';
import { startPreview } from '../helpers/server.mjs';
import { chooseMenu, chooseObjectMenu, setLanguage } from '../helpers/editor.mjs';

const WORDS = {
  en: {
    saved: 'Saved to this project',
    apply: 'Apply',
    alt: 'Alt Text',
    properties: 'Properties',
    title: 'Title',
  },
  ja: {
    saved: 'このプロジェクトに保存済み',
    apply: '適用',
    alt: '代替テキスト',
    properties: 'プロパティ',
    title: 'タイトル',
  },
};

const deckWith = async (dir) => {
  const pres = createPresentation();
  const slide = addBlankSlide(pres);
  const box = addSlideTextBox(slide, {
    x: inches(1),
    y: inches(1),
    w: inches(4),
    h: inches(1),
    text: '一枚目 First',
  });
  setShapeDescription(box, 'Before');
  setCoreProperties(pres, { title: 'Plan', creator: 'Aki' });
  const file = join(dir, 'deck.tsx');
  const source = join(dir, 'source.pptx');
  await writeFile(source, await savePresentation(pres));
  await writeFile(
    file,
    `import {readFile} from 'node:fs/promises';import {Presentation} from '@office-kit/pptx-dsl';export default <Presentation source={await readFile(${JSON.stringify(source)})} />;`,
  );
  return file;
};

for (const language of ['en', 'ja']) {
  test(
    `alt text and document properties are edited from their current values (${language})`,
    { timeout: 60000 },
    async () => {
      const dir = await mkdtemp(join(tmpdir(), 'office-alt-text-'));
      const words = WORDS[language];
      let preview, browser;
      try {
        preview = await startPreview(await deckWith(dir));
        browser = await chromium.launch({ headless: true });
        const page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
        const errors = [];
        page.on('pageerror', (e) => errors.push(e.message));
        await page.goto(preview.url);
        const editor = page.frameLocator('#editor-frame');
        await editor.getByText(WORDS.en.saved, { exact: true }).waitFor();
        if (language === 'ja') {
          await setLanguage(editor, 'ja');
          await editor.getByText(words.saved, { exact: true }).waitFor();
        }

        await chooseObjectMenu(
          editor,
          editor.locator('.hit').first(),
          language === 'ja' ? '代替テキストの表示...' : 'View Alt Text...',
        );
        const download = async () =>
          loadPresentation(
            new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
          );
        const alt = editor.getByRole('dialog', { name: words.alt, exact: true });
        const text = alt.getByRole('textbox', { name: words.alt, exact: true });
        assert.equal(await text.inputValue(), 'Before');
        await text.fill('一枚目のタイトル First title');
        await alt.getByRole('button', { name: words.apply, exact: true }).click();
        await alt.waitFor({ state: 'detached' });
        await editor.getByText(words.saved, { exact: true }).waitFor();
        assert.equal(
          getShapeDescription(getSlideShapes(getSlides(await download())[0])[0]),
          '一枚目のタイトル First title',
        );

        await chooseMenu(editor, 'file', 'file/properties');
        const properties = editor.getByRole('dialog', { name: words.properties, exact: true });
        const title = properties.getByLabel(words.title, { exact: true });
        assert.equal(await title.inputValue(), 'Plan');
        await title.fill('計画 Plan 2');
        await properties.getByRole('button', { name: words.apply, exact: true }).click();
        await properties.waitFor({ state: 'detached' });
        await editor.getByText(words.saved, { exact: true }).waitFor();
        const saved = getCoreProperties(await download());
        assert.equal(saved.title, '計画 Plan 2');
        assert.equal(saved.creator, 'Aki');
        assert.deepEqual(errors, []);
      } finally {
        await browser?.close();
        await preview?.close();
        await rm(dir, { recursive: true, force: true });
      }
    },
  );
}
