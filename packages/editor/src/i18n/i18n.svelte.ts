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
// the language in use. The language switches once they have arrived, so the UI
// never shows a mix of the two.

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

/** The language asked for; `locale` follows once its texts have loaded. */
let requested = detectInitial();
let locale = $state<Locale>(requested);
let ja: Readonly<Record<string, string>> | undefined;
let loadingJa: Promise<void> | undefined;

function loadJa(): Promise<void> {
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
  return loadingJa;
}

/** Settles once the language asked for is in use, or its texts failed to load. */
export async function localeReady(): Promise<void> {
  if (requested === 'ja' && !ja) await loadJa();
  if (requested === 'ja' && !ja) requested = 'en';
  locale = requested;
}

export function getLocale(): Locale {
  return locale;
}

/**
 * Switches every editor on the page to `next`. The header's language picker
 * remembers the choice; a host passing `locale` to `mountEditor` does not.
 */
export function setLocale(next: Locale, remember = true): Promise<void> {
  requested = next;
  if (remember && typeof localStorage !== 'undefined') localStorage.setItem(STORAGE_KEY, next);
  return localeReady();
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
