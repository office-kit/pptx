import { installRichTextSelection } from '../helpers/rich-text.mjs';
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { chromium } from 'playwright';
import {
  getTableCells,
  getTableCellParagraphs,
  getSlides,
  getSlideShapes,
  getParagraphBullet,
  getParagraphPropertiesEffective,
  getParagraphAlignment,
  getShapeParagraphElements,
  getShapeParagraphCount,
  getShapeText,
  loadPresentation,
} from '@office-kit/pptx';
import { startPreview } from '../helpers/server.mjs';
import { chooseObjectMenu, setLanguage } from '../helpers/editor.mjs';

// Exercise an incremental edit, not textarea.fill's select-all replacement.
async function fillPreservingText(input, value) {
  const before = await input.textContent();
  let start = 0;
  while (start < before.length && start < value.length && before[start] === value[start]) start++;
  let end = before.length;
  let newEnd = value.length;
  while (end > start && newEnd > start && before[end - 1] === value[newEnd - 1]) {
    end--;
    newEnd--;
  }
  await input.focus();
  await input.evaluate(
    (node, range) => {
      window.selectEditorText(node, ...range);
      node.dispatchEvent(new Event('select', { bubbles: true }));
    },
    [start, end],
  );
  if (start !== end && !value.slice(start, newEnd)) await input.press('Backspace');
  if (value.slice(start, newEnd))
    await input.page().keyboard.insertText(value.slice(start, newEnd));
}

async function commitInlineEditing(input) {
  await input.press('Control+Enter');
}

/** Opens the text's own context menu without moving its caret or selection. */
async function chooseTextMenu(editor, input, ...names) {
  await input.dispatchEvent('contextmenu', { button: 2, clientX: 200, clientY: 200 });
  for (const name of names)
    await editor
      .locator('.ctx')
      .getByRole(/\d/.test(name) ? 'menuitemradio' : 'menuitem', { name, exact: true })
      .click();
}

/** Opens the Paragraph dialog on the paragraphs of the text selection. */
async function openParagraphDialog(editor, input) {
  await input.press('Control+Alt+KeyM');
  const dialog = editor.locator('.paragraph-dialog');
  await dialog.waitFor();
  return dialog;
}

async function closeDialog(dialog, name) {
  await dialog.getByRole('button', { name, exact: true }).click();
  await dialog.waitFor({ state: 'detached' });
}

/** Waits until the saved deck satisfies `check`, which reads it afresh. */
async function eventually(check) {
  const deadline = Date.now() + 10000;
  while (!(await check())) {
    if (Date.now() > deadline) throw new Error('The saved deck did not reach the expected state');
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
}

test(
  'inline paragraph formatting follows caret and selection with pending text edits',
  { timeout: 60000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-inline-paragraph-'));
    let preview, browser, page;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={1} width={7} height={4} paragraphs={[{runs:[{text:'English',format:{bold:true}}]},{runs:[{text:'日本語',format:{italic:true}}]},{runs:[{text:'Third paragraph'}]}]} /></Slide><Slide><Text x={1} y={1} width={7} height={3} /></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
      const errors = [];
      page.on('pageerror', (e) => errors.push(e.message));
      await installRichTextSelection(page);
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      let locale = 'en';
      const saved = () =>
        editor
          .getByText(locale === 'en' ? 'Saved to this project' : 'このプロジェクトに保存済み', {
            exact: true,
          })
          .waitFor();
      const shape = async () =>
        getSlideShapes(
          getSlides(
            await loadPresentation(
              new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
            ),
          )[0],
        )[0];
      const levels = async () => {
        const pres = await loadPresentation(
          new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
        );
        const text = getSlideShapes(getSlides(pres)[0])[0];
        return Array.from(
          { length: getShapeParagraphCount(text) },
          (_, i) => getParagraphPropertiesEffective(pres, text, i).level,
        );
      };
      await saved();
      await editor.locator('.hit').first().dblclick();
      const input = editor.locator('.canvas-shell .inline-edit');
      const select = async (start, end = start) => {
        await input.focus();
        await input.evaluate(
          (node, range) => {
            window.selectEditorText(node, range.start, range.end);
            node.dispatchEvent(new Event('select', { bubbles: true }));
          },
          { start, end },
        );
      };
      const bar = editor.locator('.selection-toolbar');
      await select(9);
      await input.press('Control+e');
      await saved();
      assert.equal(getParagraphAlignment(await shape(), 1), 'ctr');
      assert.deepEqual(
        await input
          .locator('[data-text-paragraph]')
          .evaluateAll((nodes) => nodes.map((n) => getComputedStyle(n).textAlign)),
        ['left', 'center', 'left'],
      );
      assert.notEqual(getParagraphAlignment(await shape(), 0), 'ctr');
      assert.notEqual(getParagraphAlignment(await shape(), 2), 'ctr');
      for (let level = 0; level < 8; level++) await input.press('Control+BracketRight');
      await eventually(async () => (await levels())[1] === 8);
      assert.deepEqual((await levels()).slice(0, 3), [0, 8, 0]);
      await select(0, 8);
      await bar.getByRole('button', { name: 'Bullets', exact: true }).click();
      await saved();
      assert.equal(getParagraphBullet(await shape(), 0), 'bullet');
      assert.notEqual(getParagraphBullet(await shape(), 1), 'bullet');
      await fillPreservingText(input, 'Prefix\nEnglish\n日本語\nThird paragraph');
      await select(16);
      // The button names what it does next, so a centred paragraph offers Align Right.
      await bar
        .getByRole('button', { name: 'Paragraph alignment: Align Right', exact: true })
        .waitFor();
      let paragraph = await openParagraphDialog(editor, input);
      assert.equal(
        await paragraph.getByLabel('Alignment:', { exact: true }).inputValue(),
        'center',
      );
      await closeDialog(paragraph, 'Cancel');
      assert.equal(getShapeText(await shape()), 'English\n日本語\nThird paragraph');
      await fillPreservingText(input, 'English\n日本語\nThird paragraph');
      await fillPreservingText(input, 'English\n日本語\nThird paragraph\nNew paragraph');
      await select(30);
      await input.press('Control+r');
      await saved();
      assert.equal(getParagraphAlignment(await shape(), 3), 'r');
      assert.notEqual(getParagraphAlignment(await shape(), 2), 'r');
      assert.equal(getShapeParagraphElements(await shape(), 0)[0].format.bold, true);
      assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.italic, true);
      await commitInlineEditing(input);
      await editor.getByTitle('Undo (Ctrl+Z)', { exact: true }).click();
      await saved();
      assert.equal(getShapeText(await shape()), 'English\n日本語\nThird paragraph');
      await editor.getByTitle('Redo (Ctrl+Y)', { exact: true }).click();
      await saved();
      await setLanguage(editor, 'ja');
      locale = 'ja';
      await editor.locator('.hit').first().dblclick();
      await fillPreservingText(input, '\n日本語\nThird paragraph\nNew paragraph');
      await select(2);
      paragraph = await openParagraphDialog(editor, input);
      assert.equal(await paragraph.getByLabel('配置:', { exact: true }).inputValue(), 'center');
      await closeDialog(paragraph, 'キャンセル');
      await fillPreservingText(input, 'English\n日本語\nThird paragraph\nNew paragraph');
      await select(8, 28);
      // Each selected paragraph moves a level from its own; the deepest one stays.
      await input.press('Control+BracketRight');
      await saved();
      assert.deepEqual(await levels(), [0, 8, 1, 0]);
      for (const [value, stored] of [
        ['justify', 'just'],
        ['distribute', 'dist'],
      ]) {
        paragraph = await openParagraphDialog(editor, input);
        await paragraph.getByLabel('配置:', { exact: true }).selectOption(value);
        await closeDialog(paragraph, 'OK');
        await saved();
        assert.equal(getParagraphAlignment(await shape(), 1), stored);
        assert.equal(getParagraphAlignment(await shape(), 2), stored);
        assert.equal(getParagraphAlignment(await shape(), 3), 'r');
      }
      assert.equal(
        await input
          .locator('[data-text-paragraph]')
          .nth(1)
          .evaluate((node) => getComputedStyle(node).textAlignLast),
        'justify',
      );
      await input.press('Control+z');
      await saved();
      assert.equal(getParagraphAlignment(await shape(), 1), 'just');
      await commitInlineEditing(input);
      await editor.getByTitle('元に戻す (Ctrl+Z)', { exact: true }).click();
      await saved();
      await editor.getByTitle('元に戻す (Ctrl+Z)', { exact: true }).click();
      await saved();
      assert.deepEqual(await levels(), [0, 8, 0, 0]);
      await editor.getByTitle('やり直し (Ctrl+Y)', { exact: true }).click();
      await saved();
      await editor.getByTitle('やり直し (Ctrl+Y)', { exact: true }).click();
      await saved();
      await page.reload();
      await saved();
      assert.equal(getParagraphAlignment(await shape(), 1), 'just');
      assert.equal(getParagraphBullet(await shape(), 0), 'bullet');
      assert.deepEqual(await levels(), [0, 8, 1, 0]);
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);

test(
  'inline table paragraph formatting applies only within the edited cell',
  { timeout: 60000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-inline-paragraph-'));
    let preview, browser, page;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Table} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Table x={1} y={1} width={6} height={3} rows={[["First","Other"]]} /></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
      const errors = [];
      page.on('pageerror', (e) => errors.push(e.message));
      await installRichTextSelection(page);
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      let locale = 'en';
      const saved = () =>
        editor
          .getByText(locale === 'en' ? 'Saved to this project' : 'このプロジェクトに保存済み', {
            exact: true,
          })
          .waitFor();
      const shape = async () =>
        getSlideShapes(
          getSlides(
            await loadPresentation(
              new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
            ),
          )[0],
        )[0];
      await saved();
      const hit = editor.locator('.hit').first();
      const bounds = await hit.boundingBox();
      await hit.dblclick({ position: { x: bounds.width / 4, y: bounds.height / 2 } });
      const input = editor.locator('.canvas-shell .inline-edit');
      await fillPreservingText(input, 'First\nSecond');
      await input.evaluate((node) => {
        window.selectEditorText(node, 8, 8);
        node.dispatchEvent(new Event('select', { bubbles: true }));
      });
      const levelIs = (expected) =>
        eventually(async () => {
          const pres = await loadPresentation(
            new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
          );
          const cell = getTableCells(getSlideShapes(getSlides(pres)[0])[0])[0][0];
          return getParagraphPropertiesEffective(pres, cell, 1).level === expected;
        });
      const bar = editor.locator('.selection-toolbar');
      for (const next of ['Center', 'Align Right'])
        await bar
          .getByRole('button', { name: `Paragraph alignment: ${next}`, exact: true })
          .click();
      await chooseTextMenu(editor, input, 'Numbering', '1. 2. 3.');
      await saved();
      for (let level = 0; level < 3; level++) await input.press('Control+BracketRight');
      await levelIs(3);
      await input.press('Control+BracketLeft');
      await levelIs(2);
      assert.equal(await input.textContent(), 'First\nSecond');
      await input.press('Control+BracketRight');
      await saved();
      await levelIs(3);
      await input.press('Control+z');
      await levelIs(2);
      assert.equal(await input.textContent(), 'First\nSecond');
      await input.press('Control+y');
      await levelIs(3);
      let paragraph = await openParagraphDialog(editor, input);
      await paragraph.getByLabel('Line spacing:', { exact: true }).selectOption('double');
      await closeDialog(paragraph, 'OK');
      await saved();
      let cells = getTableCells(await shape());
      assert.equal(getParagraphAlignment(cells[0][0], 1), 'r');
      assert.equal(getParagraphBullet(cells[0][0], 1), 'number');
      const presForLevels = await loadPresentation(
        new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
      );
      assert.equal(getParagraphPropertiesEffective(presForLevels, cells[0][0], 1).level, 3);
      assert.deepEqual(getParagraphPropertiesEffective(presForLevels, cells[0][0], 1).lineSpacing, {
        kind: 'pct',
        value: 2,
      });
      assert.notDeepEqual(
        getParagraphPropertiesEffective(presForLevels, cells[0][0], 0).lineSpacing,
        { kind: 'pct', value: 2 },
      );
      assert.notDeepEqual(
        getParagraphPropertiesEffective(presForLevels, cells[0][1], 0).lineSpacing,
        { kind: 'pct', value: 2 },
      );
      assert.equal(getParagraphPropertiesEffective(presForLevels, cells[0][0], 0).level, 0);
      assert.equal(getParagraphPropertiesEffective(presForLevels, cells[0][1], 0).level, 0);
      assert.notEqual(getParagraphAlignment(cells[0][0], 0), 'r');
      assert.notEqual(getParagraphAlignment(cells[0][1], 0), 'r');
      await fillPreservingText(input, 'Prefix\nFirst\nSecond');
      await input.evaluate((node) => {
        window.selectEditorText(node, 15, 15);
        node.dispatchEvent(new Event('select', { bubbles: true }));
      });
      paragraph = await openParagraphDialog(editor, input);
      assert.equal(await paragraph.getByLabel('Alignment:', { exact: true }).inputValue(), 'right');
      assert.equal(
        await paragraph.getByLabel('Line spacing:', { exact: true }).inputValue(),
        'double',
      );
      await closeDialog(paragraph, 'Cancel');
      await fillPreservingText(input, 'First\nSecond');
      await input.focus();
      await input.evaluate((node) => {
        window.selectEditorText(node, 6, 12);
        node.dispatchEvent(new Event('select', { bubbles: true }));
      });
      await input.press('Control+t');
      const font = editor.getByRole('dialog', { name: 'Font', exact: true });
      await font.getByRole('checkbox', { name: 'Strikethrough', exact: true }).check();
      await font.getByRole('checkbox', { name: 'Superscript', exact: true }).check();
      await closeDialog(font, 'OK');
      await saved();
      await commitInlineEditing(input);
      await page.reload();
      await saved();
      cells = getTableCells(await shape());
      assert.equal(getParagraphAlignment(cells[0][0], 1), 'r');
      assert.equal(getParagraphBullet(cells[0][0], 1), 'number');
      assert.equal(getTableCellParagraphs(cells[0][0])[1].elements[0].format.strike, true);
      assert.equal(getTableCellParagraphs(cells[0][0])[1].elements[0].format.baseline, 0.3);
      assert.notEqual(getTableCellParagraphs(cells[0][0])[0].elements[0].format?.strike, true);
      assert.notEqual(getTableCellParagraphs(cells[0][1])[0].elements[0].format?.baseline, 0.3);
      await hit.dblclick({ position: { x: bounds.width / 4, y: bounds.height / 2 } });
      await input.focus();
      await input.evaluate((node) => {
        window.selectEditorText(node, 6, 9);
        node.dispatchEvent(new Event('select', { bubbles: true }));
      });
      await input.press('Control+Backslash');
      await saved();
      cells = getTableCells(await shape());
      assert.deepEqual(getTableCellParagraphs(cells[0][0])[1].elements[0].format ?? {}, {});
      assert.equal(getTableCellParagraphs(cells[0][0])[1].elements[1].format.strike, true);
      await commitInlineEditing(input);
      await hit.click({ button: 'right', position: { x: 2, y: 2 } });
      await editor.getByRole('menuitem', { name: 'Select', exact: true }).hover();
      await editor.getByRole('menuitem', { name: 'Select Table', exact: true }).click();
      // Right-clicking a table targets a cell, so open the table's menu from the keyboard.
      await hit.press('Shift+F10');
      await editor.getByRole('menuitem', { name: 'Format Shape...', exact: true }).click();
      await editor.getByRole('button', { name: 'Cell 1, 1', exact: true }).click();
      await editor
        .getByRole('group', { name: 'Format selected cells', exact: true })
        .getByRole('button', { name: 'Clear text formatting', exact: true })
        .click();
      await saved();
      await page.reload();
      await saved();
      cells = getTableCells(await shape());
      for (const element of getTableCellParagraphs(cells[0][0])[1].elements)
        assert.deepEqual(element.format ?? {}, {});
      assert.equal(getParagraphAlignment(cells[0][0], 1), 'r');
      assert.equal(getParagraphBullet(cells[0][0], 1), 'number');
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);

test(
  'inline paragraph spacing supports mixed selections, inheritance and history',
  { timeout: 60000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-inline-paragraph-'));
    let preview, browser, page;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={1} width={7} height={4} paragraphs={[{runs:[{text:'English',format:{bold:true}}]},{runs:[{text:'日本語',format:{italic:true}}]},{runs:[{text:'Third paragraph'}]}]} /></Slide><Slide><Text x={1} y={1} width={7} height={3} /></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
      const errors = [];
      page.on('pageerror', (e) => errors.push(e.message));
      await installRichTextSelection(page);
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      let locale = 'en';
      const saved = () =>
        editor
          .getByText(locale === 'en' ? 'Saved to this project' : 'このプロジェクトに保存済み', {
            exact: true,
          })
          .waitFor();
      const shape = async () =>
        getSlideShapes(
          getSlides(
            await loadPresentation(
              new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
            ),
          )[0],
        )[0];
      const properties = async () => {
        const pres = await loadPresentation(
          new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
        );
        const text = getSlideShapes(getSlides(pres)[0])[0];
        return Array.from({ length: getShapeParagraphCount(text) }, (_, i) =>
          getParagraphPropertiesEffective(pres, text, i),
        );
      };
      await saved();
      await editor.locator('.hit').first().dblclick();
      const input = editor.locator('.canvas-shell .inline-edit');
      const select = async (start, end = start) => {
        await input.focus();
        await input.evaluate(
          (node, range) => {
            window.selectEditorText(node, range.start, range.end);
            node.dispatchEvent(new Event('select', { bubbles: true }));
          },
          { start, end },
        );
      };

      await select(9);
      let paragraph = await openParagraphDialog(editor, input);
      await paragraph.getByLabel('Line spacing:', { exact: true }).selectOption('oneHalf');
      await paragraph.getByLabel('Before:', { exact: true }).fill('6');
      await paragraph.getByLabel('After:', { exact: true }).fill('12');
      await closeDialog(paragraph, 'OK');
      await saved();
      let props = await properties();
      assert.deepEqual(props[1].lineSpacing, { kind: 'pct', value: 1.5 });
      assert.equal(props[1].spcBefPts, 6);
      assert.equal(props[1].spcAftPts, 12);
      const spacing = await input
        .locator('[data-text-paragraph]')
        .nth(1)
        .evaluate((n) => {
          const css = getComputedStyle(n);
          const span = n.querySelector('span');
          const spanCss = span ? getComputedStyle(span) : null;
          return {
            line: spanCss ? parseFloat(spanCss.lineHeight) / parseFloat(spanCss.fontSize) : NaN,
            before: parseFloat(css.marginTop),
            after: parseFloat(css.marginBottom),
            zoom: Number(css.getPropertyValue('--text-zoom')),
          };
        });
      // One line is 1.2 em, so 1.5 lines are 1.8 em.
      assert.ok(Math.abs(spacing.line - 1.8) < 0.01, JSON.stringify(spacing));
      assert.ok(Math.abs(spacing.before - 8 * spacing.zoom) < 0.01);
      assert.ok(Math.abs(spacing.after - 16 * spacing.zoom) < 0.01);
      assert.notDeepEqual(props[0].lineSpacing, props[1].lineSpacing);
      assert.notEqual(props[2].spcAftPts, 12);
      await select(0, 12);
      paragraph = await openParagraphDialog(editor, input);
      assert.equal(
        await paragraph
          .getByLabel('Line spacing:', { exact: true })
          .evaluate((node) => node.selectedOptions[0].textContent),
        'Mixed',
      );
      assert.equal(await paragraph.getByLabel('Before:', { exact: true }).inputValue(), '');
      await paragraph.getByLabel('Line spacing:', { exact: true }).selectOption('exact');
      await paragraph.getByLabel('At:', { exact: true }).fill('24');
      await closeDialog(paragraph, 'OK');
      await saved();
      props = await properties();
      assert.deepEqual(props[0].lineSpacing, { kind: 'pts', value: 24 });
      assert.deepEqual(props[1].lineSpacing, props[0].lineSpacing);
      assert.notDeepEqual(props[2].lineSpacing, props[0].lineSpacing);
      await commitInlineEditing(input);
      await editor.getByTitle('Undo (Ctrl+Z)', { exact: true }).click();
      await saved();
      props = await properties();
      assert.notDeepEqual(props[0].lineSpacing, { kind: 'pts', value: 24 });
      assert.deepEqual(props[1].lineSpacing, { kind: 'pct', value: 1.5 });
      await editor.getByTitle('Redo (Ctrl+Y)', { exact: true }).click();
      await saved();
      await setLanguage(editor, 'ja');
      locale = 'ja';
      // The format pane drops a paragraph's own spacing, so it follows the layout again.
      await chooseObjectMenu(editor, editor.locator('.hit').first(), 'サイズと位置...');
      const pane = editor.locator('.paragraphs');
      const change = async (name, value) => {
        const control = pane.getByLabel(name, { exact: true });
        await control.fill(value);
        await control.press('Tab');
        await saved();
      };
      await pane.getByLabel('対象の段落', { exact: true }).selectOption('1');
      await pane.getByLabel('行間の指定方法', { exact: true }).selectOption('inherit');
      await change('段落前（pt）', '');
      await change('段落後（pt）', '0');
      await saved();
      await page.reload();
      await saved();
      props = await properties();
      assert.deepEqual(props[0].lineSpacing, { kind: 'pts', value: 24 });
      assert.notDeepEqual(props[1].lineSpacing, props[0].lineSpacing);
      assert.notEqual(props[1].spcBefPts, 6);
      assert.equal(props[1].spcAftPts, 0);
      assert.notEqual(props[2].spcAftPts, 12);
      assert.equal(getShapeParagraphElements(await shape(), 0)[0].format.bold, true);
      assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.italic, true);
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);

for (const control of ['keyboard', 'toolbar'])
  test(
    `inline ${control} formatting toggles current runs after pending edits`,
    { timeout: 60000 },
    async () => {
      const dir = await mkdtemp(join(tmpdir(), 'office-inline-paragraph-'));
      let preview, browser, page;
      try {
        const file = join(dir, 'deck.tsx');
        await writeFile(
          file,
          `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={1} width={7} height={4} paragraphs={[{runs:[{text:'English',format:{bold:true}}]},{runs:[{text:'日本語',format:{italic:true}}]},{runs:[{text:'Third paragraph'}]}]} /></Slide><Slide><Text x={1} y={1} width={7} height={3} /></Slide></Presentation>`,
        );
        preview = await startPreview(file);
        browser = await chromium.launch({ headless: true });
        page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
        const errors = [];
        page.on('pageerror', (e) => errors.push(e.message));
        await installRichTextSelection(page);
        await page.goto(preview.url);
        const editor = page.frameLocator('#editor-frame');
        let locale = 'en';
        const saved = () =>
          editor
            .getByText(locale === 'en' ? 'Saved to this project' : 'このプロジェクトに保存済み', {
              exact: true,
            })
            .waitFor();
        const shape = async () =>
          getSlideShapes(
            getSlides(
              await loadPresentation(
                new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
              ),
            )[0],
          )[0];
        await saved();
        await editor.locator('.hit').first().dblclick();
        const input = editor.locator('.canvas-shell .inline-edit');
        await fillPreservingText(input, 'Prefix\nEnglish\n日本語\nThird paragraph');
        await input.evaluate((node) => {
          window.selectEditorText(node, 7, 14);
          node.dispatchEvent(new Event('select', { bubbles: true }));
        });
        const bar = editor.locator('.selection-toolbar');
        const toggle = async (key, label) => {
          if (control === 'keyboard') await input.press(key);
          else await bar.getByRole('button', { name: label, exact: true }).click();
        };
        // The toolbar leaves out what the Font dialog and the shortcuts cover.
        const fontEffects = async (dialogName, edits) => {
          await input.press('Control+t');
          const dialog = editor.getByRole('dialog', { name: dialogName, exact: true });
          for (const [name, checked] of edits)
            await dialog.getByRole('checkbox', { name, exact: true }).setChecked(checked);
          await closeDialog(dialog, 'OK');
          await saved();
        };
        assert.equal(
          await bar.getByRole('button', { name: 'Bold', exact: true }).getAttribute('aria-pressed'),
          'true',
        );
        assert.equal(getShapeText(await shape()), 'English\n日本語\nThird paragraph');
        await toggle('Control+b', 'Bold');
        await saved();
        let text = await shape();
        assert.equal(getShapeParagraphElements(text, 1)[0].format.bold, false);
        assert.equal(getShapeParagraphElements(text, 2)[0].format.italic, true);
        assert.equal(
          await bar.getByRole('button', { name: 'Bold', exact: true }).getAttribute('aria-pressed'),
          'false',
        );
        await toggle('Meta+i', 'Italic');
        await saved();
        assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.italic, true);
        await toggle('Control+i', 'Italic');
        await saved();
        assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.italic, false);
        if (control === 'toolbar') {
          await fontEffects('Font', [
            ['Strikethrough', true],
            ['Superscript', true],
          ]);
          assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.strike, true);
          assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.baseline, 0.3);
          await fontEffects('Font', [['Subscript', true]]);
          assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.baseline, -0.25);
        }
        await toggle('Meta+u', 'Underline');
        await saved();
        assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.underline, true);
        await commitInlineEditing(input);
        await editor.getByTitle('Undo (Ctrl+Z)', { exact: true }).click();
        await saved();
        assert.notEqual(getShapeParagraphElements(await shape(), 1)[0].format.underline, true);
        await editor.getByTitle('Redo (Ctrl+Y)', { exact: true }).click();
        await saved();
        await setLanguage(editor, 'ja');
        locale = 'ja';
        await editor.locator('.hit').first().dblclick();
        await input.focus();
        await input.evaluate((node) => {
          window.selectEditorText(node, 7, 14);
          node.dispatchEvent(new Event('select', { bubbles: true }));
        });
        await toggle('Control+u', '下線');
        await saved();
        assert.equal(
          await bar.getByRole('button', { name: '下線', exact: true }).getAttribute('aria-pressed'),
          'false',
        );
        if (control === 'toolbar') {
          await fontEffects('フォント', [
            ['取り消し線', false],
            ['下付き', false],
          ]);
        }
        await page.reload();
        await saved();
        text = await shape();
        if (control === 'toolbar') {
          assert.equal(getShapeParagraphElements(text, 1)[0].format.strike, false);
          assert.equal(getShapeParagraphElements(text, 1)[0].format.baseline, 0);
          assert.equal(getShapeParagraphElements(text, 2)[0].format.baseline, undefined);
        }
        assert.equal(getShapeText(text), 'Prefix\nEnglish\n日本語\nThird paragraph');
        assert.equal(getShapeParagraphElements(text, 1)[0].format.underline, false);
        assert.equal(getShapeParagraphElements(text, 1)[0].format.bold, false);
        assert.equal(getShapeParagraphElements(text, 2)[0].format.italic, true);
        await editor.locator('.hit').first().dblclick();
        await input.focus();
        await input.evaluate((node) => {
          window.selectEditorText(node, 7, 14);
          node.dispatchEvent(new Event('select', { bubbles: true }));
        });
        await input.press('Control+Backslash');
        await saved();
        assert.deepEqual(getShapeParagraphElements(await shape(), 1)[0].format ?? {}, {});
        await commitInlineEditing(input);
        await editor.getByTitle('元に戻す (Ctrl+Z)', { exact: true }).click();
        await saved();
        assert.equal(getShapeParagraphElements(await shape(), 1)[0].format.underline, false);
        await editor.getByTitle('やり直し (Ctrl+Y)', { exact: true }).click();
        await saved();
        await setLanguage(editor, 'en');
        locale = 'en';
        await editor.locator('.hit').first().dblclick();
        await input.focus();
        await fillPreservingText(input, 'Prefix\nEnglish\n日本語です\nThird paragraph');
        await input.evaluate((node) => {
          window.selectEditorText(node, 15, 20);
          node.dispatchEvent(new Event('select', { bubbles: true }));
        });
        await input.press('Meta+Backslash');
        await saved();
        await page.reload();
        await saved();
        text = await shape();
        assert.equal(getShapeText(text), 'Prefix\nEnglish\n日本語です\nThird paragraph');
        assert.deepEqual(getShapeParagraphElements(text, 2)[0].format ?? {}, {});
        assert.equal(getShapeParagraphElements(text, 0)[0].format.bold, true);
        assert.deepEqual(errors, []);
      } finally {
        await browser?.close();
        await preview?.close();
        await rm(dir, { recursive: true, force: true });
      }
    },
  );

test(
  'inline list markers preserve text offsets and nested numbering in both languages',
  { timeout: 60000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-inline-list-'));
    let preview, browser;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={1} width={7} height={4} size={24}>{'English\\n日本語\\nThird'}</Text></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
      await installRichTextSelection(page);
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      await editor.locator('.hit').first().dblclick();
      const input = editor.locator('.canvas-shell .inline-edit');
      const levelIs = (index, expected) =>
        eventually(async () => {
          const pres = await loadPresentation(
            new Uint8Array(await (await fetch(preview.url + '/deck.pptx')).arrayBuffer()),
          );
          const shape = getSlideShapes(getSlides(pres)[0])[0];
          return getParagraphPropertiesEffective(pres, shape, index).level === expected;
        });
      const select = async (start, end = start) => {
        await input.focus();
        await input.evaluate(
          (node, range) => {
            window.selectEditorText(node, range.start, range.end);
            node.dispatchEvent(new Event('select', { bubbles: true }));
          },
          { start, end },
        );
      };
      const labels = () =>
        input
          .locator('[data-text-paragraph]')
          .evaluateAll((nodes) => nodes.map((n) => n.getAttribute('data-list-marker')));
      const expectLabels = async (expected) => {
        for (const [index, label] of expected.entries()) {
          await input
            .locator(`[data-text-paragraph]:nth-of-type(${index + 1})[data-list-marker="${label}"]`)
            .waitFor();
        }
        assert.deepEqual(await labels(), expected);
      };
      await select(0, 17);
      await chooseTextMenu(editor, input, 'Numbering', '1. 2. 3.');
      await expectLabels(['1.', '2.', '3.']);
      await select(8);
      await input.press('Tab');
      await expectLabels(['1.', '1.', '2.']);
      assert.equal(await input.evaluate((n) => n === document.activeElement), true);
      await commitInlineEditing(input);
      await editor.getByTitle('Undo (Ctrl+Z)', { exact: true }).click();
      await editor.getByText('Saved to this project', { exact: true }).waitFor();
      await editor.locator('.hit').first().dblclick();
      await expectLabels(['1.', '2.', '3.']);
      await commitInlineEditing(input);
      await editor.getByTitle('Redo (Ctrl+Y)', { exact: true }).click();
      await editor.getByText('Saved to this project', { exact: true }).waitFor();
      await editor.locator('.hit').first().dblclick();
      await expectLabels(['1.', '1.', '2.']);
      await select(8, 17);
      await input.press('Control+BracketRight');
      await expectLabels(['1.', '1.', '1.']);
      await input.press('Shift+Tab');
      await expectLabels(['1.', '1.', '2.']);
      await select(8);
      for (let level = 1; level < 8; level++) await input.press('Control+BracketRight');
      await levelIs(1, 8);
      await input.press('Tab');
      assert.equal(await input.evaluate((n) => n === document.activeElement), true);
      await levelIs(1, 8);
      for (let level = 8; level > 1; level--) await input.press('Control+BracketLeft');
      await levelIs(1, 1);
      await input.evaluate((n) =>
        n.dispatchEvent(
          new KeyboardEvent('keydown', {
            key: 'Tab',
            isComposing: true,
            bubbles: true,
            cancelable: true,
          }),
        ),
      );
      await editor.getByText('Saved to this project', { exact: true }).waitFor();
      await levelIs(1, 1);
      assert.equal(await input.textContent(), 'English\n日本語\nThird');
      const marker = await input
        .locator('[data-text-paragraph]')
        .first()
        .evaluate((n) => {
          const css = getComputedStyle(n, '::before');
          return {
            content: css.content,
            size: css.fontSize,
            textSize: getComputedStyle(n.querySelector('span')).fontSize,
          };
        });
      assert.equal(marker.content, '"1."');
      assert.equal(marker.size, marker.textSize);
      await select(8, 11);
      const copied = await input.evaluate((n) => {
        const clipboardData = new DataTransfer();
        n.dispatchEvent(
          new ClipboardEvent('copy', { clipboardData, bubbles: true, cancelable: true }),
        );
        return clipboardData.getData('text/plain');
      });
      assert.equal(copied, '日本語');
      await input.press('ArrowRight');
      await input.press('Enter');
      await input.pressSequentially('Nested');
      await expectLabels(['1.', '1.', '2.', '2.']);
      assert.equal(await input.textContent(), 'English\n日本語\nNested\nThird');
      await commitInlineEditing(input);
      await editor.getByText('Saved to this project', { exact: true }).waitFor();
      await setLanguage(editor, 'ja');
      await editor.locator('.hit').first().dblclick();
      await expectLabels(['1.', '1.', '2.', '2.']);
      await select(0, 7);
      await editor
        .locator('.selection-toolbar')
        .getByRole('button', { name: '箇条書き', exact: true })
        .click();
      await expectLabels(['•', '1.', '2.', '1.']);
      await input.focus();
      await input.press('Shift+Tab');
      await levelIs(0, 0);
      assert.equal(await input.evaluate((n) => n === document.activeElement), true);
      await select(8);
      await input.press('Meta+BracketLeft');
      await expectLabels(['•', '1.', '1.', '2.']);
      await page.screenshot({ path: join(tmpdir(), 'pptx-pr287-inline-lists.png') });
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);

test(
  'inline undo crosses formatting boundaries without losing pending redo',
  { timeout: 60000 },
  async () => {
    const dir = await mkdtemp(join(tmpdir(), 'office-inline-history-'));
    let preview, browser;
    try {
      const file = join(dir, 'deck.tsx');
      await writeFile(
        file,
        `import {Presentation,Slide,Text} from '@office-kit/pptx-dsl';export default <Presentation><Slide><Text x={1} y={1} width={7} height={4}>English 日本語</Text></Slide></Presentation>`,
      );
      preview = await startPreview(file);
      browser = await chromium.launch({ headless: true });
      const page = await browser.newPage({ viewport: { width: 1500, height: 1000 } });
      const errors = [];
      page.on('pageerror', (error) => errors.push(error.message));
      await installRichTextSelection(page);
      await page.goto(preview.url);
      const editor = page.frameLocator('#editor-frame');
      await editor.locator('.hit').first().dblclick();
      const input = editor.locator('.canvas-shell .inline-edit');
      const select = async (start, end = start) => {
        await input.focus();
        await input.evaluate(
          (node, range) => {
            window.selectEditorText(node, ...range);
            node.dispatchEvent(new Event('select', { bubbles: true }));
          },
          [start, end],
        );
      };
      const bold = async (expected) => {
        await input
          .locator('span[style*="font-weight: bold"]')
          .first()
          .waitFor({ state: expected ? 'visible' : 'hidden', timeout: 5000 });
      };
      await select(0, 11);
      await input.press('Control+b');
      await bold(true);
      await input.press('Control+z');
      await bold(false);
      assert.equal(await input.evaluate((node) => document.activeElement === node), true);
      await input.press('Control+Shift+z');
      await bold(true);
      await select(11);
      await page.keyboard.insertText('です');
      assert.equal(await input.textContent(), 'English 日本語です');
      await input.press('Control+z');
      assert.equal(await input.textContent(), 'English 日本語');
      await input.press('Control+z');
      await bold(false);
      await input.press('Control+y');
      await bold(true);
      await input.press('Control+y');
      assert.equal(await input.textContent(), 'English 日本語です');
      // A new edit after undo branches history and cannot replay old text offsets.
      await input.press('Control+z');
      await input.press('Control+z');
      await bold(false);
      await select(11);
      await page.keyboard.insertText('!');
      await input.press('Control+y');
      assert.equal(await input.textContent(), 'English 日本語!');
      await select(0, 12);
      await input.press('Control+b');
      await bold(true);
      await input.press('Meta+z');
      await bold(false);
      assert.equal(await input.textContent(), 'English 日本語');
      await input.press('Meta+Shift+z');
      await bold(true);
      assert.equal(await input.textContent(), 'English 日本語!');
      // Native history events and rapid keyboard requests share the same ordering.
      await input.evaluate((node) => {
        node.dispatchEvent(
          new InputEvent('beforeinput', {
            inputType: 'historyUndo',
            bubbles: true,
            cancelable: true,
          }),
        );
        node.dispatchEvent(
          new KeyboardEvent('keydown', {
            key: 'z',
            ctrlKey: true,
            shiftKey: true,
            bubbles: true,
            cancelable: true,
          }),
        );
        node.dispatchEvent(
          new KeyboardEvent('keydown', {
            key: 'z',
            ctrlKey: true,
            bubbles: true,
            cancelable: true,
          }),
        );
      });
      await bold(false);
      await editor.locator('.canvas-shell .inline-edit[aria-busy="false"]').waitFor();
      await bold(false);
      assert.equal(await input.textContent(), 'English 日本語');
      assert.deepEqual(errors, []);
    } finally {
      await browser?.close();
      await preview?.close();
      await rm(dir, { recursive: true, force: true });
    }
  },
);
