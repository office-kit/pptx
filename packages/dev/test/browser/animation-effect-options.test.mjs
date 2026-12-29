import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import { getSlideAnimations, getSlides, loadPresentation } from '@office-kit/pptx';
import { startPreview } from '../helpers/server.mjs';
import { openSlideFormat, setLanguage } from '../helpers/editor.mjs';

// The effects' own options (Spin's direction and amount, Grow/Shrink's
// direction and size, Transparency's amount, the colour of the colour effects)
// in the animation pane, in English and Japanese, and a new preset taking its
// own duration.
const DECK = `import {Presentation,Slide,Shape} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Shape preset="rect" x={1} y={1} width={3} height={1} text="One" /></Slide></Presentation>`;

const open = async () => {
  const dir = await mkdtemp(join(tmpdir(), 'office-effect-options-'));
  const file = join(dir, 'deck.tsx');
  await writeFile(file, DECK);
  const preview = await startPreview(file);
  const browser = await chromium.launch({ headless: true });
  const page = await browser.newPage({ viewport: { width: 1512, height: 900 } });
  const errors = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto(preview.url + '/editor');
  await page.getByText('Saved to this project', { exact: true }).waitFor();
  const pane = page.locator('section[data-animation-pane]');
  const steps = async () =>
    getSlideAnimations(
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
  const list = (name) => pane.getByRole('combobox', { name, exact: true });
  const options = async (name) =>
    (await list(name).locator('option').allTextContents()).map((text) => text.trim());
  const shown = (name) => list(name).evaluate((node) => node.selectedOptions[0].textContent.trim());
  const choose = (name, label) => changed(() => list(name).selectOption({ label }));
  const setEffect = (effect) => changed(() => list('Effect 1').selectOption(effect));
  const add = async (effect) => {
    await list('New effect').selectOption(effect);
    await changed(() => pane.getByRole('button', { name: 'Add animation', exact: true }).click());
  };
  const close = async () => {
    await browser.close();
    await preview.close();
    await rm(dir, { recursive: true, force: true });
  };
  await openSlideFormat(page);
  return {
    page,
    pane,
    errors,
    steps,
    changed,
    list,
    options,
    shown,
    choose,
    setEffect,
    add,
    close,
  };
};

test(
  'the emphasis effects offer their own options and write them',
  { timeout: 300000 },
  async () => {
    const ui = await open();
    const { page, pane, steps, changed, list, options, shown, choose, setEffect } = ui;
    try {
      await ui.add('spin');
      assert.deepEqual(await options('Direction 1'), ['Clockwise', 'Counterclockwise']);
      assert.deepEqual(await options('Amount 1'), [
        'Quarter Spin',
        'Half Spin',
        'Full Spin',
        'Two Spins',
      ]);
      assert.deepEqual(await options('Sequence 1'), [
        'As One Object',
        'All at Once',
        'By Paragraph',
      ]);
      await choose('Direction 1', 'Counterclockwise');
      await choose('Amount 1', 'Quarter Spin');
      let [step] = await steps();
      assert.deepEqual(
        [step.effect, step.spinDirection, step.spinDegrees],
        ['spin', 'counterclockwise', 90],
      );
      assert.equal(await shown('Direction 1'), 'Counterclockwise');
      assert.equal(await shown('Amount 1'), 'Quarter Spin');

      await setEffect('growShrink');
      await choose('Direction 1', 'Horizontal');
      await choose('Amount 1', 'Huge');
      [step] = await steps();
      assert.deepEqual([step.scaleDirection, step.scalePercent], ['horizontal', 400]);

      await setEffect('transparency');
      await choose('Amount 1', '75%');
      [step] = await steps();
      assert.equal(step.transparencyPercent, 75);

      // A colour effect's options are the palette: a standard colour, then a
      // tint of a theme colour, each written and shown as the one chosen.
      await setEffect('fillColor');
      assert.equal(await list('Sequence 1').count(), 0, 'it colours the shape itself');
      const palette = page.getByRole('menu', { name: 'Color 1', exact: true });
      const swatch = (name) => palette.getByRole('menuitemradio', { name, exact: true });
      const openPalette = () => pane.getByRole('button', { name: 'Color 1', exact: true }).click();
      await openPalette();
      assert.deepEqual(
        await palette
          .getByRole('group')
          .evaluateAll((groups) => groups.map((g) => g.getAttribute('aria-label'))),
        ['Theme Colors', 'Standard Colors'],
      );
      await changed(() => swatch('Red').click());
      [step] = await steps();
      assert.equal(step.color, '#FF0000');
      await openPalette();
      assert.equal(await swatch('Red').getAttribute('aria-checked'), 'true');
      await changed(() => swatch('Accent 1, Lighter 80%').click());
      [step] = await steps();
      assert.deepEqual(step.color, {
        color: 'scheme:accent1',
        colorTransforms: [
          { kind: 'lumMod', value: 0.2 },
          { kind: 'lumOff', value: 0.8 },
        ],
      });
      await openPalette();
      assert.equal(await swatch('Accent 1, Lighter 80%').getAttribute('aria-checked'), 'true');
      await changed(() => swatch('Blue').click());
      [step] = await steps();
      assert.equal(step.color, '#0070C0');
      assert.deepEqual(ui.errors, []);
    } finally {
      await ui.close();
    }
  },
);

test(
  'a new preset takes its own duration; an option keeps the one set',
  { timeout: 300000 },
  async () => {
    const ui = await open();
    const { pane, steps, changed, choose, setEffect } = ui;
    try {
      const duration = pane.getByRole('spinbutton', { name: 'Duration (ms) 1', exact: true });
      const setDuration = (value) =>
        changed(async () => {
          await duration.fill(value);
          await duration.press('Enter');
        });
      await ui.add('fadeIn');
      assert.equal(await duration.inputValue(), '500');
      await setDuration('3000');
      assert.equal((await steps())[0].durationMs, 3000);
      // Shape's default is two seconds, whatever the effect before it ran for.
      await setEffect('shapeIn');
      assert.equal((await steps())[0].durationMs, 2000);
      assert.equal(await duration.inputValue(), '2000');
      await setDuration('4000');
      // An option of the same preset keeps it.
      await choose('Shapes 1', 'Diamond');
      assert.deepEqual(
        (await steps()).map((step) => [step.effect, step.shape, step.durationMs]),
        [['shapeIn', 'diamond', 4000]],
      );
      // An exit takes its own default too.
      await setEffect('bounceOut');
      assert.equal((await steps())[0].durationMs, 2000);
      assert.deepEqual(ui.errors, []);
    } finally {
      await ui.close();
    }
  },
);

test('Japanese: the emphasis options and their headings', { timeout: 300000 }, async () => {
  const ui = await open();
  const { page, options, changed, list } = ui;
  try {
    await ui.add('growShrink');
    await setLanguage(page, 'ja');
    assert.deepEqual(await options('方向 1'), ['両方向', '水平方向', '垂直方向']);
    assert.deepEqual(await options('量 1'), ['極小', '小', '大', '特大']);
    assert.deepEqual(await options('連続 1'), ['1 つのオブジェクトとして', 'すべて同時', '段落別']);
    // Spin's, too.
    await changed(() => list('効果 1').selectOption({ label: 'スピン' }));
    assert.deepEqual(await options('方向 1'), ['時計回り', '反時計回り']);
    assert.deepEqual(await options('量 1'), ['4 分の 1 回転', '半回転', '1 回転', '2 回転']);
    assert.deepEqual(ui.errors, []);
  } finally {
    await ui.close();
  }
});
