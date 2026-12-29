import assert from 'node:assert/strict';
import { copyFile, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import {
  getShapeImageBytes,
  getShapeName,
  getShapePlaceholderType,
  getShapeRunFormatEffective,
  getSlideLayout,
  getSlideLayoutPartName,
  getSlideMasterPartNames,
  getSlideShapes,
  getSlides,
  getTemplateSlide,
  loadPresentation,
} from '@office-kit/pptx';
import { startPreview, waitForState } from '../helpers/server.mjs';

const DECK = `import {readFileSync} from 'node:fs';
import {Presentation} from '@office-kit/pptx-dsl';
export default <Presentation source={new Uint8Array(readFileSync(new URL('./template.pptx', import.meta.url)))} />;`;
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);

test(
  'a template logo and title are edited on the canvas and reach the slides',
  { timeout: 120000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-template-editing-'));
    let preview, browser;
    try {
      await copyFile(
        new URL('../../../../test/fixtures/minimal/layout-decoration.pptx', import.meta.url),
        join(dir, 'template.pptx'),
      );
      const file = join(dir, 'deck.tsx');
      await writeFile(file, DECK);
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
      const errors = [];
      page.on('pageerror', (error) => errors.push(error.message));
      await page.goto(preview.url + '/editor');
      await page.locator('.hit').first().waitFor();
      const deck = async () =>
        loadPresentation(
          new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
        );
      const changed = async (action) => {
        const before = (await waitForState(preview.url, () => true)).revision;
        await action();
        await waitForState(preview.url, (state) => state.revision !== before);
        return deck();
      };
      const layoutPart = getSlideLayoutPartName(getSlideLayout(getSlides(await deck())[0]));
      const template = (pres) => getSlideShapes(getTemplateSlide(pres, layoutPart));
      const index = (shapes, match) => shapes.findIndex(match);

      const edit = page.getByRole('button', { name: 'Edit template', exact: true });
      if (!(await edit.isVisible()))
        await page.getByRole('button', { name: 'Format', exact: true }).click();
      await edit.click();
      const toolbar = page.getByRole('toolbar', { name: 'Selection', exact: true });
      const shapes = template(await deck());

      const logo = page.locator('.hit').nth(index(shapes, (s) => getShapeName(s) === 'Logo'));
      await logo.click();
      await toolbar.getByRole('button', { name: 'Replace', exact: true }).click();
      const dialog = page.getByRole('dialog', { name: 'Replace image', exact: true });
      await dialog
        .locator('input[type="file"]')
        .setInputFiles({ name: 'logo.png', mimeType: 'image/png', buffer: PNG });
      let pres = await changed(() => dialog.locator('button[type="submit"]').click());
      const saved = template(pres).find((s) => getShapeName(s) === 'Logo');
      assert.deepEqual(Buffer.from(getShapeImageBytes(saved)), PNG);

      const title = page
        .locator('.hit')
        .nth(index(shapes, (s) => getShapePlaceholderType(s) === 'title'));
      const box = await title.boundingBox();
      await page.mouse.click(box.x + 3, box.y + box.height - 3);
      pres = await changed(() =>
        toolbar.getByRole('button', { name: 'Bold', exact: true }).click(),
      );
      const heading = getSlideShapes(getSlides(pres)[0]).find((s) =>
        ['title', 'ctrTitle'].includes(getShapePlaceholderType(s)),
      );
      assert.equal(getShapeRunFormatEffective(pres, heading, 0, 0).bold, true);

      await page.keyboard.press('Escape');
      pres = await changed(() =>
        page.getByLabel('Add a placeholder', { exact: true }).selectOption('picture'),
      );
      assert.equal(getShapePlaceholderType(template(pres).at(-1)), 'pic');
      assert.equal(await page.locator('.hit.selected').count(), 1);

      const masters = getSlideMasterPartNames(pres).length;
      pres = await changed(() =>
        page.getByRole('button', { name: 'New master', exact: true }).click(),
      );
      assert.equal(getSlideMasterPartNames(pres).length, masters + 1);
      pres = await changed(() =>
        page.getByRole('button', { name: 'Delete master', exact: true }).click(),
      );
      assert.equal(getSlideMasterPartNames(pres).length, masters);

      // The format panel belongs to the template too, so opening it stays there.
      const format = page.getByRole('button', { name: 'Format', exact: true });
      await format.click();
      await format.click();
      await page.getByRole('button', { name: 'New master', exact: true }).waitFor();
      await page.getByRole('button', { name: 'Back to slides', exact: true }).click();
      assert.equal(await toolbar.count(), 0);
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);
