import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import {
  getShapeFill,
  getShapeText,
  getSlideShapes,
  getSlides,
  loadPresentation,
} from '../../../../dist/index.js';
import { expandFormatSections } from '../helpers/format-pane.mjs';
import { startPreview } from '../helpers/server.mjs';
import { setLanguage } from '../helpers/editor.mjs';

test(
  'slide background fill supports multiple selections, undo and saved reloads',
  { timeout: 120000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-background-'));
    let preview, browser;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={1} width={3} height={2} fill="#00FF00">First</Text><Text x={6} y={1} width={3} height={2} fill="#FF0000">Second</Text></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage({ viewport: { width: 1500, height: 1100 } });
      const errors = [];
      page.on('pageerror', (error) => errors.push(error.message));
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      const saved = () => editor.getByText('Saved to this project', { exact: true }).waitFor();
      const read = async () => {
        const pres = await loadPresentation(
          new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
        );
        return getSlideShapes(getSlides(pres)[0]).map((shape) => getShapeFill(shape));
      };
      const undo = async () => {
        await editor.getByTitle('Undo (Ctrl+Z)', { exact: true }).click();
        await saved();
      };
      const redo = async () => {
        await editor.getByTitle('Redo (Ctrl+Y)', { exact: true }).click();
        await saved();
      };
      await saved();
      await editor.locator('.hit').first().click();
      const originals = await read();
      await editor.locator('.canvas-shell .inline-edit').fill('Edited first');
      await editor
        .locator('.hit')
        .nth(1)
        .click({ modifiers: ['Shift'] });
      await saved();
      const edited = await loadPresentation(
        new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
      );
      assert.equal(getShapeText(getSlideShapes(getSlides(edited)[0])[0]), 'Edited first');
      await page.keyboard.press('Escape');
      await editor.locator('.hit').first().click();
      await editor.locator('.canvas-shell .inline-edit').waitFor();
      await editor.locator('.stage').click({ position: { x: 8, y: 8 } });
      assert.equal(await editor.locator('.canvas-shell .inline-edit').count(), 0);
      assert.equal(await editor.locator('.hit.selected').count(), 0);
      await editor.locator('.hit').first().click();
      await editor
        .locator('.hit')
        .nth(1)
        .click({ modifiers: ['Shift'] });
      await editor
        .locator('.hit')
        .nth(1)
        .click({ button: 'right', position: { x: 2, y: 2 } });
      await editor.getByRole('menuitem', { name: 'Format Shape...', exact: true }).click();
      await expandFormatSections(editor, 'Fill', 'Line');
      await editor.getByRole('radio', { name: 'Slide background fill', exact: true }).check();
      await saved();
      assert.deepEqual(await read(), [{ kind: 'background' }, { kind: 'background' }]);
      await undo();
      assert.deepEqual(await read(), originals);
      await redo();
      assert.deepEqual(await read(), [{ kind: 'background' }, { kind: 'background' }]);
      await page.reload();
      await saved();
      await editor
        .locator('.hit')
        .first()
        .click({ button: 'right', position: { x: 2, y: 2 } });
      await editor.getByRole('menuitem', { name: 'Format Shape...', exact: true }).click();
      await expandFormatSections(editor, 'Fill', 'Line');
      await editor.locator('.hit').first().click();
      assert.equal(
        await editor.getByRole('radio', { name: 'Slide background fill', exact: true }).isChecked(),
        true,
      );
      await editor.getByRole('radio', { name: 'Solid fill', exact: true }).check();
      await saved();
      assert.equal((await read())[0].kind, 'solid');
      assert.equal((await read())[1].kind, 'background');
      await undo();
      await setLanguage(editor, 'ja');
      assert.equal(
        await editor
          .getByRole('radio', { name: '塗りつぶし（スライドの背景）', exact: true })
          .isChecked(),
        true,
      );
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);
