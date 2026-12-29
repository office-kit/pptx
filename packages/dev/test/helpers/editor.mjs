/** Picks an item of the menu button's menus by its id, such as `view/outline-view`. */
export async function chooseMenu(editor, menu, item) {
  await editor.locator('[data-menu="app"]').click();
  await editor.locator(`[data-item="${menu}"]`).click();
  await editor.locator(`[data-item="${item}"]`).click();
}

export const setLanguage = (editor, language) =>
  chooseMenu(editor, 'language', `language/${language}`);

export const openOutline = (editor) => chooseMenu(editor, 'view', 'view/outline-view');

export const openNormal = (editor) => editor.locator('.statusbar .views button').first().click();

async function chooseContextItems(editor, names) {
  // A submenu can hold an item named like its parent (Group ▸ Group).
  for (const name of names)
    await editor
      .locator('.ctx-item')
      .and(editor.getByLabel(name, { exact: true }))
      .last()
      .click();
}

/** Right-clicks the slide's corner, where no object is, and picks an item. */
export async function chooseSlideMenu(editor, ...names) {
  await editor.locator('.stage').click({ button: 'right', position: { x: 3, y: 3 } });
  await chooseContextItems(editor, names);
}

/** Right-clicks an object, selecting it, and picks an item. */
export async function chooseObjectMenu(editor, target, ...names) {
  await target.click({ button: 'right' });
  await chooseContextItems(editor, names);
}

/** Shows the slide's format pane: Format Background and the slide options. */
export async function openSlideFormat(editor) {
  const pane = editor.locator('#format-panel');
  if (!(await pane.isVisible()))
    await editor
      .locator('.topbar')
      .getByRole('button', { name: /^(Format|書式)$/ })
      .click();
  await pane.waitFor();
}

/** Puts a picture file on the slide with the Image button. */
export async function insertImage(page, editor, file) {
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    editor.locator('[data-tool="image"]').click(),
  ]);
  await chooser.setFiles(file);
}

/** Picks an entry of the insert bar's More menu, such as `Text Art`. */
export async function insertFromMore(editor, name) {
  await editor.locator('[data-tool="more"]').click();
  await editor.locator('.insert-bar').getByRole('menuitem', { name, exact: true }).click();
}

/** Puts a table on the slide with the Table button's size grid. */
export async function insertTable(editor, columns, rows) {
  await editor.locator('[data-tool="table"]').click();
  const grid = editor.locator('.insert-bar .grid');
  const width = await grid.evaluate((node) => Number(node.style.getPropertyValue('--columns')));
  await grid
    .locator('.cell')
    .nth((rows - 1) * width + columns - 1)
    .click();
}

/** Opens the review comments from the top bar, whose button also closes them. */
export async function openComments(editor) {
  const dialog = editor.getByRole('dialog', { name: /^(Comments|コメント)$/ });
  if (!(await dialog.isVisible()))
    await editor
      .locator('.topbar')
      .getByRole('button', { name: /^(Comments|コメント)$/ })
      .click();
  return dialog;
}

/**
 * Waits until an object stops moving on screen. The canvas refits a frame or
 * more after a bar above it opens, so a position read before that is stale.
 */
export async function settledBox(target) {
  const sample = () =>
    target.evaluate(async (node) => {
      const read = () => {
        const { x, y, width, height } = node.getBoundingClientRect();
        return JSON.stringify([x, y, width, height]);
      };
      let last = read();
      for (let still = 0; still < 10;) {
        await new Promise((resolve) => requestAnimationFrame(resolve));
        const next = read();
        still = next === last ? still + 1 : 0;
        last = next;
      }
    });
  await sample();
  return target.boundingBox();
}
