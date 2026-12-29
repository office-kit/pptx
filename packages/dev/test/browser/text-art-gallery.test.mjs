import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import {
  getShapeRunFormat,
  getShapeText,
  getShapeText3D,
  getSlides,
  getSlideShapes,
  loadPresentation,
} from '@office-kit/pptx';
import { startPreview } from '../helpers/server.mjs';
import { insertFromMore } from '../helpers/editor.mjs';

const DECK = `import {Presentation,Slide,Shape} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Shape preset="rect" x={1} y={1} width={6} height={1} text="Title" /></Slide></Presentation>`;

// The reference desktop app's (Mac) gallery, in order (test/fixtures/native/text-art-capture.md).
const PRESETS = [
  'Fill: Black, Text color 1; Shadow',
  'Fill: Blue, Accent color 1; Shadow',
  'Fill: Red, Accent color 2; Outline: Red, Accent color 2',
  'Fill: White; Outline: Aqua, Accent color 5; Shadow',
  'Gradient Fill, Gray',
  'Fill: Purple, Accent color 4; Soft Bevel',
  'Gradient Fill: Aqua, Accent color 5; Reflection',
  'Gradient Fill: Purple, Accent color 4; Outline: Purple, Accent color 4',
  'Fill: White; Outline: Blue, Accent color 1; Glow: Blue, Accent color 1',
  'Fill: Olive Green, Accent color 3; Sharp Bevel',
  'Fill: Black, Text color 1; Outline: White, Background color 1; Hard Shadow: White, Background color 1',
  'Fill: Black, Text color 1; Outline: White, Background color 1; Hard Shadow: Aqua, Accent color 5',
  'Fill: Aqua, Accent color 5; Outline: White, Background color 1; Hard Shadow: Aqua, Accent color 5',
  'Fill: White; Outline: Red, Accent color 2; Hard Shadow: Red, Accent color 2',
  'Fill: Tan, Background color 2; Inner Shadow',
  'Pattern Fill: White; Dark Upward Diagonal Stripe; Shadow',
  'Pattern Fill: Olive Green, Accent color 3, Narrow Horizontal Stripe; Inner Shadow',
  'Pattern Fill: Blue, Accent color 1, 50%; Hard Shadow: Blue, Accent color 1',
  'Pattern Fill: Aqua, Accent color 5, Light Downward Diagonal Stripe; Outline: Aqua, Accent color 5',
  'Pattern Fill: Dark Blue, Dark Upward Diagonal Stripe; Hard Shadow',
];

test(
  'Text Art gallery matches the reference desktop app: twenty swatches, inserted in the pick',
  { timeout: 180000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-text-art-gallery-'));
    const file = join(dir, 'deck.tsx');
    await writeFile(file, DECK);
    let preview;
    let browser;
    try {
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage({ viewport: { width: 1512, height: 900 } });
      await page.goto(preview.url + '/editor');
      await page.getByText('Saved to this project', { exact: true }).waitFor();
      const shapes = async () =>
        getSlideShapes(
          getSlides(
            await loadPresentation(
              new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
            ),
          )[0],
        );
      const changed = async (action) => {
        const before = await (await fetch(preview.url + '/editor/state')).json();
        await action();
        for (let i = 0; i < 200; i += 1) {
          const state = await (await fetch(preview.url + '/editor/state')).json();
          if (!state.building && state.revision !== before.revision) return;
          await new Promise((resolve) => setTimeout(resolve, 50));
        }
        throw new Error('The edit was not saved');
      };
      const swatches = (menu) =>
        menu
          .locator('.grid [role="menuitem"]')
          .evaluateAll((nodes) =>
            nodes.map((node) => [node.getAttribute('aria-label'), node.getAttribute('title')]),
          );

      await insertFromMore(page, 'Text Art');
      const gallery = page.getByRole('menu', { name: 'Text Art', exact: true });
      const listed = await swatches(gallery);
      assert.deepEqual(
        listed.map(([label]) => label),
        PRESETS,
      );
      for (const [label, title] of listed) assert.equal(title, label);

      // Arrow keys move through the 5-column grid.
      const focused = () => page.evaluate(() => document.activeElement?.getAttribute('aria-label'));
      assert.equal(await focused(), PRESETS[0]);
      await page.keyboard.press('ArrowRight');
      assert.equal(await focused(), PRESETS[1]);
      await page.keyboard.press('ArrowLeft');
      await page.keyboard.press('ArrowDown');
      assert.equal(await focused(), PRESETS[5]);
      await page.keyboard.press('ArrowDown');
      assert.equal(await focused(), PRESETS[10]);
      await page.keyboard.press('ArrowDown');
      assert.equal(await focused(), PRESETS[15]);
      // Down from the last row goes to the last swatch.
      await page.keyboard.press('ArrowDown');
      assert.equal(await focused(), PRESETS[19]);
      await page.keyboard.press('ArrowUp');
      assert.equal(await focused(), PRESETS[14]);
      await page.keyboard.press('Home');
      assert.equal(await focused(), PRESETS[0]);

      await changed(() =>
        gallery
          .getByRole('menuitem', {
            name: 'Fill: White; Outline: Aqua, Accent color 5; Shadow',
            exact: true,
          })
          .click(),
      );
      assert.equal(await gallery.count(), 0);
      const count = (await shapes()).length;
      const white = getShapeRunFormat((await shapes()).at(-1), 0, 0);
      assert.equal(white.bold, true);
      assert.equal(white.color, '#FFFFFF');
      assert.deepEqual(white.outline, { color: 'accent5', widthEmu: 10160 });
      assert.equal(white.shadow.opacity, 0.3);
      await changed(() => page.getByRole('button', { name: 'Undo', exact: true }).click());
      assert.equal((await shapes()).length, count - 1);

      // The bevels write the text body's 3-D.
      const insert = async (name) => {
        await insertFromMore(page, 'Text Art');
        await changed(() => gallery.getByRole('menuitem', { name, exact: true }).click());
        return (await shapes()).at(-1);
      };
      const beveled = await insert('Fill: Olive Green, Accent color 3; Sharp Bevel');
      assert.equal(getShapeRunFormat(beveled, 0, 0).color, 'accent3');
      assert.deepEqual(getShapeText3D(beveled).bevelTop, {
        widthEmu: 63500,
        heightEmu: 12700,
        preset: 'angle',
      });

      // The new object holds "Your text here" in the pick.
      const inserted = await insert('Gradient Fill, Gray');
      assert.equal(getShapeText(inserted), 'Your text here');
      const format = getShapeRunFormat(inserted, 0, 0);
      assert.equal(format.size, 54);
      assert.equal(format.textFill.kind, 'gradient');
      assert.deepEqual(
        format.textFill.stops.map((stop) => [stop.offset, stop.color]),
        [
          [0.21, '#53575C'],
          [0.88, '#C5C7CA'],
        ],
      );
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);
