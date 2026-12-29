// The editor's views, named after the reference desktop app's (Mac) View menu. Reading View and
// Slide Show are not modes of the editing window: the reference desktop app opens them in a
// window of their own.
export type ViewMode = 'normal' | 'outline' | 'sorter' | 'slideMaster';

/** Views with the slide editor, where the Notes and Comments status bar buttons appear. */
export function isSlideEditingView(mode: ViewMode): boolean {
  return mode === 'normal' || mode === 'outline';
}
