/**
 * Steps in the browser that the flows repeat: going to a page, clicking and
 * typing into elements by their data-testid, waiting for text, acting as
 * another person, approving and taking screenshots.
 */
import path from 'node:path';
import type { ElementHandle, HTTPRequest, Page } from 'puppeteer-core';
import { BASE, SHOTS, sleep } from './harness';
import { checkContrast } from './contrast';
import { checkBanners, checkWidths } from './widths';

// pauses that let the page settle: a CSS transition before a screenshot, a re-render after
// switching person
const BEFORE_SHOT_MS = 350;
const AFTER_SWITCH_MS = 600;
const CLICK_TIMEOUT_MS = 15000;
const TEXT_TIMEOUT_MS = 20000;
const MENU_ITEM_TIMEOUT_MS = 3000;
/** long enough for a dialog a press opens to be drawn, to measure it */
const DIALOG_OPEN_MS = 150;
const SWITCH_ATTEMPTS = 4;
/** how long `settled` waits for the page's requests to end */
const SETTLE_TIMEOUT_MS = 30000;

const byTestId = (testId: string): string => `[data-testid="${testId}"]`;

export class Ui {
  /**
   * The page's requests not yet ended. Puppeteer's own count (waitForNetworkIdle) keeps a request
   * the old document had open when a new one is loaded and never hears its end, so every wait
   * after it runs out of time (a top-bar poll caught by a navigation): a document load starts
   * the count again.
   */
  private readonly open = new Set<HTTPRequest>();

  /** `base`: the server this page talks to, the run's main one unless another is given */
  constructor(
    readonly page: Page,
    readonly base = BASE,
  ) {
    // a page holding unsaved edits or merge decisions asks before it is left (unit tests check
    // that); a flow that moves on means to, and what was held is kept past the page anyway
    page.on('dialog', (dialog) => {
      if (dialog.type() === 'beforeunload') void dialog.accept();
    });
    page.on('request', (request) => {
      if (request.isNavigationRequest() && request.frame() === page.mainFrame()) this.open.clear();
      this.open.add(request);
    });
    page.on('requestfinished', (request) => this.open.delete(request));
    page.on('requestfailed', (request) => this.open.delete(request));
  }

  /** Waits until no request of this page has been open for `idleMs`. */
  async settled(idleMs = 300): Promise<void> {
    const giveUpAt = Date.now() + SETTLE_TIMEOUT_MS;
    let quietSince = Date.now();
    while (Date.now() - quietSince < idleMs) {
      if (Date.now() > giveUpAt) {
        const left = [...this.open].map((request) => `${request.method()} ${request.url()}`);
        throw new Error(`the page did not settle; still open: ${left.join(', ')}`);
      }
      if (this.open.size > 0) quietSince = Date.now();
      await sleep(50);
    }
  }

  /** Goes to a page; the first visit to each page measures it for sideways scroll (widths.ts). */
  async go(appPath: string): Promise<void> {
    await this.page.goto(`${this.base}${appPath}`, { waitUntil: 'networkidle0' });
    await checkWidths(this.page);
    await checkBanners(this.page);
    await checkContrast(this.page);
  }

  /** Waits until the app's address is `appPath`, and measures the page as `go` does. */
  async at(appPath: string): Promise<void> {
    await this.page.waitForFunction((wanted) => location.pathname === wanted, {}, appPath);
    await this.settled().catch(() => undefined);
    await checkWidths(this.page);
    await checkBanners(this.page);
    await checkContrast(this.page);
  }

  /** Measures the page as it is now, in a state a flow names, as `go` measures a page it opens. */
  async measure(state: string): Promise<void> {
    await checkWidths(this.page, state);
    await checkContrast(this.page, state);
  }

  /** A dialog the last press opened, measured once by its name (contrast.ts). */
  private async measureDialog(): Promise<void> {
    await sleep(DIALOG_OPEN_MS);
    const name = await this.page.evaluate(() => {
      const dialog = document.querySelector('[role="dialog"], [role="alertdialog"], dialog[open]');
      if (!dialog) return null;
      const labelledBy = dialog.getAttribute('aria-labelledby');
      return (
        dialog.getAttribute('aria-label') ??
        (labelledBy ? document.getElementById(labelledBy)?.textContent : null) ??
        dialog.querySelector('h1, h2, h3')?.textContent ??
        'a dialog'
      ).trim();
    });
    if (name) await checkContrast(this.page, `the dialog “${name}”`);
  }

  async shot(name: string, fullPage = false): Promise<void> {
    // full-page captures start from the top so the sticky header is not caught mid-page
    if (fullPage) await this.page.evaluate(() => window.scrollTo(0, 0));
    await sleep(BEFORE_SHOT_MS);
    await this.page.screenshot({ path: path.join(SHOTS, `${name}.png`), fullPage });
    console.log(`    screenshot ${name}.png`);
  }

  /** The element with this data-testid once it is visible. */
  async visible(testId: string, timeout?: number): Promise<ElementHandle> {
    const element = await this.page.waitForSelector(byTestId(testId), { visible: true, timeout });
    if (!element) throw new Error(`${testId} did not appear`);
    return element;
  }

  async click(testId: string): Promise<void> {
    const element = await this.visible(testId, CLICK_TIMEOUT_MS);
    await element.click();
    await this.measureDialog();
  }

  /** Presses a button once it can be pressed: not disabled, and not held (aria-disabled) while the page checks. */
  async press(testId: string): Promise<void> {
    const ready = `${byTestId(testId)}:not([disabled]):not([aria-disabled='true'])`;
    const element = await this.page.waitForSelector(ready, {
      visible: true,
      timeout: CLICK_TIMEOUT_MS,
    });
    if (!element) throw new Error(`${testId} could not be pressed`);
    await element.click();
    await this.measureDialog();
  }

  /** Replaces the contents of an input with `text`, as a person typing would. */
  async type(testId: string, text: string): Promise<void> {
    const element = await this.visible(testId);
    await element.click();
    await element.evaluate((input) => (input as HTMLInputElement).select?.());
    await element.type(text);
  }

  async upload(testId: string, file: string): Promise<void> {
    const input = (await this.page.waitForSelector(
      byTestId(testId),
    )) as ElementHandle<HTMLInputElement> | null;
    if (!input) throw new Error(`${testId} did not appear`);
    await input.uploadFile(file);
  }

  async waitText(text: string, timeout = TEXT_TIMEOUT_MS): Promise<void> {
    await this.page.waitForFunction(
      (wanted) => document.body.innerText.includes(wanted),
      { timeout },
      text,
    );
    // what a flow waits for is often a banner: measured the first time it is seen (widths.ts)
    await checkBanners(this.page);
  }

  /** Clicks the first element matching `selector` whose text includes `text`. */
  async clickText(selector: string, text: string): Promise<void> {
    await this.page.waitForFunction(
      (sel, wanted) =>
        [...document.querySelectorAll(sel)].some((element) =>
          (element as HTMLElement).innerText.includes(wanted),
        ),
      {},
      selector,
      text,
    );
    await this.page.evaluate(
      (sel, wanted) => {
        const match = [...document.querySelectorAll(sel)].find((element) =>
          (element as HTMLElement).innerText.includes(wanted),
        );
        (match as HTMLElement | undefined)?.click();
      },
      selector,
      text,
    );
  }

  /** The visible text of the first element matching `selector`. */
  async textOf(selector: string): Promise<string> {
    return this.page.$eval(selector, (element) => (element as HTMLElement).innerText);
  }

  /** The id at the end of the current address, after `prefix` ('/d/' or '/cr/'). */
  idInUrl(prefix: '/d/' | '/cr/' | '/f/'): number {
    return Number(this.page.url().split(prefix)[1]);
  }

  async scrollIntoView(selector: string, block: ScrollLogicalPosition): Promise<void> {
    await this.page.evaluate(
      (sel, position) => document.querySelector(sel)?.scrollIntoView({ block: position }),
      selector,
      block,
    );
  }

  async switchUser(id: string): Promise<void> {
    // The switcher is a toggle, so a click that lands while the menu is already open closes it.
    // Retry until the menu item is actually visible instead of assuming one click opens it.
    let switched = false;
    for (let attempt = 0; attempt < SWITCH_ATTEMPTS && !switched; attempt++) {
      await this.click('user-switcher');
      const item = await this.page
        .waitForSelector(byTestId(`as-${id}`), { visible: true, timeout: MENU_ITEM_TIMEOUT_MS })
        .catch(() => null);
      if (item) {
        await item.click();
        switched = true;
      }
    }
    if (!switched) throw new Error(`Could not open the person menu to act as ${id}`);
    await sleep(AFTER_SWITCH_MS);
  }

  async approveAs(user: string, crId: number): Promise<void> {
    await this.switchUser(user);
    await this.go(`/cr/${crId}`);
    await this.click('approve');
    await this.click('submit-review');
    await this.waitText('Approved');
  }

  /**
   * Until the merge button is there and can be pressed: not disabled, and not held or busy
   * (aria-disabled) while the page checks. Asking only whether it is disabled passed at once while
   * the button was not drawn yet, or held.
   */
  async mergeEnabled(): Promise<void> {
    await this.page.waitForSelector(
      '[data-testid="merge-button"]:not([disabled]):not([aria-disabled="true"])',
      { visible: true },
    );
  }

  /** The kinds of change tagged inside `selector`, in order. */
  async kindsIn(selector: string): Promise<string[]> {
    return this.page.$$eval(`${selector} .kchip`, (chips) =>
      chips.map((chip) => (chip as HTMLElement).dataset.kind ?? ''),
    );
  }

  /** The kinds of the entries in the list of changes, in order. */
  async listedKinds(): Promise<string[]> {
    return this.page.$$eval('[data-testid="change-item"]', (items) =>
      items.map((item) => (item as HTMLElement).dataset.kind ?? ''),
    );
  }

  /**
   * Scrolls so the kind filter is at the top of a screenshot, just below the sticky top bar (which
   * would otherwise cover it, and take the clicks meant for it), with a little room above it.
   */
  async scrollToFilter(): Promise<void> {
    await this.page.evaluate(() => {
      document.querySelector('[data-testid="kind-filter"]')?.scrollIntoView({ block: 'start' });
      const bar = document.querySelector('.topbar')?.getBoundingClientRect().height ?? 0;
      window.scrollBy(0, -(bar + 12));
    });
  }
}
