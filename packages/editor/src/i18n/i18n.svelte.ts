// Editor localization.
//
// Strategy: the English string IS the message key, so wrapping a literal in
// `t('New')` needs no separate key table — only Japanese overrides are stored
// (`ja.ts`). A missing override falls back to the English key, so the UI is
// never blank in either language. Capability / category labels come from the
// manifest, which already carries `labelEn` / `labelJa`.
//
// `locale` is a module-level `$state`; because `t()` / `capLabel()` read it,
// any component template or `$derived` that calls them re-renders when the
// language switches. That is the whole reactivity story — no context, no props.
//
// The overrides are a large share of the editor's size, so they load only for
// the language in use; until they arrive the UI shows the English keys.

export type Locale = 'ja' | 'en';

const STORAGE_KEY = 'ok-editor-locale';

function detectInitial(): Locale {
  if (typeof localStorage !== 'undefined') {
    const stored = localStorage.getItem(STORAGE_KEY);
    if (stored === 'ja' || stored === 'en') return stored;
  }
  if (typeof navigator !== 'undefined' && navigator.language?.toLowerCase().startsWith('ja')) {
    return 'ja';
  }
  return 'en';
}

let locale = $state<Locale>(detectInitial());
let ja = $state.raw<Readonly<Record<string, string>>>();
let loadingJa: Promise<void> | undefined;

/** Settles once the texts of the language in use have loaded or failed to. */
export async function localeReady(): Promise<void> {
  if (locale === 'en' || ja) return;
  loadingJa ??= import('./ja.ts').then(
    (module) => {
      ja = module.ja;
    },
    (error: unknown) => {
      // English is better than no editor. The next call tries again.
      loadingJa = undefined;
      reportError(error);
    },
  );
  await loadingJa;
}

export function getLocale(): Locale {
  // What measures or lays out the UI by its language has to run again when the
  // texts arrive.
  void ja;
  return locale;
}

/**
 * Switches every editor on the page to `next`. The header's language picker
 * remembers the choice; a host passing `locale` to `mountEditor` does not.
 */
export function setLocale(next: Locale, remember = true): void {
  locale = next;
  void localeReady();
  if (remember && typeof localStorage !== 'undefined') localStorage.setItem(STORAGE_KEY, next);
}

export const LOCALES: ReadonlyArray<{ id: Locale; label: string }> = [
  { id: 'en', label: 'English' },
  { id: 'ja', label: '日本語' },
];

/** Translate an English-keyed UI string to the active locale. */
export function t(key: string): string {
  if (locale === 'en') return key;
  return ja?.[key] ?? key;
}

/** A capability's label in the active locale. */
export function capLabel(cap: { labelEn: string; labelJa: string }): string {
  return locale === 'ja' ? cap.labelJa : cap.labelEn;
}

/** A category label (from `CATEGORY_LABELS`) in the active locale. */
export function catLabel(label: { en: string; ja: string }): string {
  return locale === 'ja' ? label.ja : label.en;
}
