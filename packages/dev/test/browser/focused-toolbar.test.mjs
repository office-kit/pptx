// The editor without its ribbon: one top bar, a toolbar by the selection, and
// every menu behind one button.
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import {
  getShapeRunFormat,
  getShapeText,
  getSlideShapes,
  getSlides,
  getTableCells,
  isTableShape,
  loadPresentation,
} from '@office-kit/pptx';
import { startPreview } from '../helpers/server.mjs';

test(
  'the focused toolbar inserts, formats and reaches every menu',
  { timeout: 120000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-focused-toolbar-'));
    let preview;
    let browser;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={3} width={4} height={1}>One</Text></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage({ viewport: { width: 1400, height: 900 } });
      const errors = [];
      page.on('pageerror', (error) => errors.push(error.message));
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      const saved = () => editor.getByText('Saved to this project', { exact: true }).waitFor();
      const shapes = async () => {
        const bytes = await (await fetch(preview.url + '/deck.pptx')).arrayBuffer();
        return getSlideShapes(getSlides(await loadPresentation(new Uint8Array(bytes)))[0]);
      };
      await saved();

      // The choice is remembered.
      await editor.getByRole('button', { name: 'Fewer tools', exact: true }).click();
      await editor.locator('.ribbon').first().waitFor({ state: 'detached' });
      await page.reload();
      await saved();
      assert.equal(await editor.locator('.ribbon').count(), 0);
      assert.equal(await editor.getByRole('tab', { name: 'Home', exact: true }).count(), 0);

      // Every menu hangs under one button.
      await editor.locator('[data-menu="app"]').click();
      const labels = await editor
        .locator('.menu[data-depth="0"]')
        .getByRole('menuitem')
        .evaluateAll((items) => items.map((item) => item.getAttribute('aria-label')));
      assert.deepEqual(labels, [
        'File',
        'Edit',
        'View',
        'Insert',
        'Format',
        'Arrange',
        'Tools',
        'Slide Show',
        'Help',
        'Language',
      ]);
      await page.keyboard.press('Escape');

      // Typing replaces the text of a new text box.
      const insert = editor.getByRole('toolbar', { name: 'Insert', exact: true });
      await insert.getByRole('button', { name: 'Text', exact: true }).click();
      await editor.locator('.canvas-shell .inline-edit').waitFor();
      await page.keyboard.type('Hello');
      await page.keyboard.press('Escape');
      await saved();
      assert.equal(getShapeText((await shapes()).at(-1)), 'Hello');

      // The toolbar by the selection formats it, and does not cover it.
      const toolbar = editor.getByRole('toolbar', { name: 'Selection', exact: true });
      await toolbar.getByRole('button', { name: 'Bold', exact: true }).click();
      await saved();
      assert.equal(getShapeRunFormat((await shapes()).at(-1), 0, 0).bold, true);
      const bar = await toolbar.boundingBox();
      const selection = await editor.locator('.hit.selected').boundingBox();
      assert.ok(
        bar.y + bar.height <= selection.y || bar.y >= selection.y + selection.height,
        JSON.stringify({ bar, selection }),
      );
      await toolbar.getByRole('button', { name: 'Delete', exact: true }).click();
      await saved();
      assert.equal((await shapes()).length, 1);
      await toolbar.waitFor({ state: 'detached' });

      // Arrow keys size a table; Enter inserts it.
      await insert.getByRole('button', { name: 'Table', exact: true }).click();
      await editor.getByRole('dialog', { name: 'Insert table', exact: true }).waitFor();
      await page.keyboard.press('ArrowRight');
      await page.keyboard.press('ArrowUp');
      await page.keyboard.press('Enter');
      await saved();
      const cells = getTableCells((await shapes()).find(isTableShape));
      assert.deepEqual([cells.length, cells[0].length], [2, 4]);

      await editor.getByRole('button', { name: 'All tools', exact: true }).click();
      await editor.getByRole('tab', { name: 'Home', exact: true }).waitFor();
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);
