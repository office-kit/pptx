// Normal view shows the notes pane by default, as the reference desktop app does. Open it
// only when hidden (the Notes button toggles), then focus it as the button
// does when it opens the pane.
export async function openNotes(editor) {
  const button = editor.getByRole('button', { name: 'Notes', exact: true });
  if ((await button.getAttribute('aria-pressed')) !== 'true') await button.click();
  else await editor.getByRole('textbox', { name: 'Notes content', exact: true }).focus();
}

/** Formats the notes selection with the Font dialog, opened from the keyboard. */
export async function setNotesFont(editor, input, change) {
  await input.press('Control+t');
  const dialog = editor.getByRole('dialog', { name: 'Font', exact: true });
  await change(dialog);
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await dialog.waitFor({ state: 'detached' });
}

export async function chooseRed(dialog) {
  await dialog.getByRole('button', { name: 'Font color', exact: true }).click();
  await dialog.getByRole('menuitemradio', { name: 'Red', exact: true }).click();
}
