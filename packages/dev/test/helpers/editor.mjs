/** Picks an item of the menu button's menus by its id, such as `view/outline-view`. */
async function chooseMenu(editor, menu, item) {
  await editor.locator('[data-menu="app"]').click();
  await editor.locator(`[data-item="${menu}"]`).click();
  await editor.locator(`[data-item="${item}"]`).click();
}

export const setLanguage = (editor, language) =>
  chooseMenu(editor, 'language', `language/${language}`);

export const openOutline = (editor) => chooseMenu(editor, 'view', 'view/outline-view');

export const openNormal = (editor) => editor.locator('.statusbar .views button').first().click();

/** Right-clicks the slide's corner, where no object is, and picks an item. */
export async function chooseSlideMenu(editor, ...names) {
  await editor.locator('.stage').click({ button: 'right', position: { x: 3, y: 3 } });
  for (const name of names)
    await editor
      .locator('.ctx')
      .getByRole('button')
      .or(editor.locator('.ctx-item'))
      .and(editor.getByLabel(name, { exact: true }))
      .click();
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
