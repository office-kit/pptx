// Preloaded with `node --import` by the browser tests. The editor opens without
// its ribbon; most of these tests drive the ribbon and the menu bar, so they
// start with it shown. A test of the focused toolbar sets the preference itself.
import { chromium } from 'playwright';

const launch = chromium.launch.bind(chromium);
chromium.launch = async (options) => {
  const browser = await launch(options);
  const newContext = browser.newContext.bind(browser);
  // Browser.newPage creates its context through this method too.
  browser.newContext = async (contextOptions) => {
    const context = await newContext(contextOptions);
    await context.addInitScript(() => {
      let settings;
      try {
        settings = JSON.parse(localStorage.getItem('office-guide-settings') ?? '{}');
      } catch {
        return; // about:blank and sandboxed frames have no storage.
      }
      if (settings.ribbon === undefined)
        localStorage.setItem(
          'office-guide-settings',
          JSON.stringify({ ...settings, ribbon: true }),
        );
    });
    return context;
  };
  return browser;
};
