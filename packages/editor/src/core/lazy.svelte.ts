// Parts of the editor that are not on screen when it opens (dialogs, the tabs
// behind Home, the master views) are loaded after it has been shown.

const PRELOAD_FALLBACK_DELAY = 1000;

export interface LazyModule<T> {
  /**
   * The module once it has loaded. Reading it starts the load, and a template
   * that read it renders again when the module arrives.
   */
  readonly current: T | undefined;
  preload(): void;
}

/**
 * `onerror` is told when a part the user asked for cannot be loaded. A failed
 * load is tried again on the next read; a failed preload stays silent.
 */
export function lazyModule<T>(
  load: () => Promise<T>,
  onerror: (error: unknown) => void,
): LazyModule<T> {
  let module = $state.raw<T>();
  let pending: Promise<void> | undefined;
  let wanted = false;

  function start(): void {
    pending ??= load().then(
      (loaded) => {
        module = loaded;
      },
      (error: unknown) => {
        pending = undefined;
        if (wanted) onerror(error);
        wanted = false;
      },
    );
  }

  return {
    get current() {
      if (module === undefined) {
        wanted = true;
        start();
      }
      return module;
    },
    preload: start,
  };
}

/** Runs `task` when the browser is idle; the returned function cancels it. */
export function whenIdle(task: () => void): () => void {
  // Safari has no requestIdleCallback.
  if (typeof requestIdleCallback === 'undefined') {
    const timer = setTimeout(task, PRELOAD_FALLBACK_DELAY);
    return () => clearTimeout(timer);
  }
  const handle = requestIdleCallback(task);
  return () => cancelIdleCallback(handle);
}
