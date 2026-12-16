/**
 * Nothing on a page is wider than the page: checked on every page the run visits, at a phone's
 * width, a tablet's and a desktop's, and on the printed pages at the width A4 leaves inside its margins. A page
 * that scrolls sideways, or a table that runs past its card, hides what is at its edge; on paper
 * it is simply cut off, and the printed evidence pack is the record.
 */
import type { Page } from 'puppeteer-core';
import { ok, sleep } from './harness';

/** A phone, a tablet held upright, and a laptop. */
export const SCREEN_WIDTHS = [375, 768, 1440] as const;
/** A4 is 210 mm; the pack prints with 14 mm margins each side: 182 mm at 96 px per inch. */
export const A4_CONTENT_PX = Math.floor((182 / 25.4) * 96);
/** Pages people print: a change request's comparison and its evidence pack. */
const PRINTED = [/^\/cr\/\d+$/, /^\/cr\/\d+\/evidence$/];
/** long enough for the layout to follow a change of width */
const SETTLE_MS = 150;

/** The share of the screen's height a bar kept in view at the bottom may take: past it, it covers the page. */
const KEPT_IN_VIEW_SHARE = 0.45;

/** What runs past the page or past its container, at the width the page has now. */
async function overflows(page: Page): Promise<string[]> {
  return page.evaluate((share) => {
    const found: string[] = [];
    // a bar kept in view at the foot of the screen (the merge footer) that covers the page
    for (const element of document.body.querySelectorAll<HTMLElement>('*')) {
      const look = getComputedStyle(element);
      if (look.position !== 'sticky' && look.position !== 'fixed') continue;
      if (look.bottom === 'auto') continue;
      const height = element.getBoundingClientRect().height;
      if (height > innerHeight * share) {
        const name = element.getAttribute('data-testid') ?? element.className;
        found.push(
          `${name} kept in view is ${Math.round(height)} px tall, past ${share * 100}% of the screen`,
        );
      }
    }
    const root = document.documentElement;
    const extra = root.scrollWidth - root.clientWidth;
    if (extra > 1) {
      // name what sticks out: the outermost elements past the edge, widest first
      const past = [...document.body.querySelectorAll('*')]
        .map((element) => ({ element, right: element.getBoundingClientRect().right }))
        .filter(({ right }) => right > root.clientWidth + 1)
        // what a box clips or scrolls (a sheet's tabs, a grid) is not what widens the page
        .filter(({ element }) => {
          for (
            let box = element.parentElement;
            box && box !== document.body;
            box = box.parentElement
          )
            if (getComputedStyle(box).overflowX !== 'visible') return false;
          return true;
        })
        .toSorted((a, b) => b.right - a.right);
      const named: Element[] = [];
      for (const { element } of past) {
        if (named.some((outer) => outer.contains(element) || element.contains(outer))) continue;
        named.push(element);
        if (named.length === 3) break;
      }
      const names = named.map((element) => {
        const id = element.getAttribute('data-testid');
        const classes =
          element.className && typeof element.className === 'string'
            ? element.className.trim().split(/\s+/).slice(0, 2).join('.')
            : '';
        return id ?? `${element.tagName.toLowerCase()}${classes ? `.${classes}` : ''}`;
      });
      found.push(`the page scrolls sideways by ${extra} px (${names.join(', ')})`);
    }
    // words squeezed into a sliver beside something wider read one word to a line: a sentence of
    // its own (six words or more) narrower than this has been left too little of the row
    const SLIVER_PX = 110;
    for (const element of document.body.querySelectorAll('*')) {
      const own = [...element.childNodes]
        .filter((node) => node.nodeType === Node.TEXT_NODE)
        .map((node) => node.textContent ?? '')
        .join(' ')
        .trim();
      if (own.split(/\s+/).length < 6) continue;
      const box = element.getBoundingClientRect();
      if (!box.width || box.width >= SLIVER_PX) continue;
      // inside a box that scrolls or clips sideways (a table's columns), narrow is by design
      let inScroller = false;
      for (let up = element.parentElement; up && up !== document.body; up = up.parentElement)
        if (getComputedStyle(up).overflowX !== 'visible') inScroller = true;
      if (inScroller) continue;
      const id = element.getAttribute('data-testid');
      const name = id ?? `“${own.slice(0, 40)}${own.length > 40 ? '…' : ''}”`;
      found.push(`${name} is squeezed to ${Math.round(box.width)} px wide`);
    }
    // a control cut off by a box that clips (a card): the page does not widen, but the end of
    // its label, or the control itself, is out of sight and out of reach
    for (const control of document.body.querySelectorAll('button, a.btn, input, select')) {
      const box = control.getBoundingClientRect();
      if (!box.width) continue;
      for (let up = control.parentElement; up && up !== document.body; up = up.parentElement) {
        const overflowX = getComputedStyle(up).overflowX;
        // a box that scrolls sideways is reached by scrolling it
        if (overflowX === 'auto' || overflowX === 'scroll') break;
        if (overflowX !== 'hidden' && overflowX !== 'clip') continue;
        const past = Math.round(box.right - up.getBoundingClientRect().right);
        if (past > 1) {
          const id = control.getAttribute('data-testid');
          const words = (control.textContent ?? '').trim().slice(0, 40);
          found.push(`${id ?? `“${words}”`} is cut off ${past} px by its box`);
        }
        break;
      }
    }
    for (const table of document.querySelectorAll('table')) {
      if (!table.getClientRects().length) continue;
      const parent = table.parentElement;
      if (!parent) continue;
      // inside a container that scrolls sideways on purpose (a sheet's grid), what is past its
      // edge is reached by scrolling it; one that clips would cut the table off
      let limit: Element = parent;
      let scrolls = false;
      for (
        let box: Element | null = parent;
        box && box !== document.body;
        box = box.parentElement
      ) {
        const overflowX = getComputedStyle(box).overflowX;
        if (overflowX === 'auto' || overflowX === 'scroll') {
          scrolls = true;
          break;
        }
        if (overflowX === 'hidden' || overflowX === 'clip') {
          limit = box;
          break;
        }
      }
      if (scrolls) continue;
      const edge = Math.min(
        parent.getBoundingClientRect().right,
        limit.getBoundingClientRect().right,
      );
      const past = Math.round(table.getBoundingClientRect().right - edge);
      const name =
        table.getAttribute('data-testid') ??
        table.getAttribute('aria-label') ??
        (table.className ? `table.${table.className.trim().split(/\s+/).join('.')}` : 'a table');
      if (past > 1) found.push(`${name} runs ${past} px past its container`);
    }
    return found;
  }, KEPT_IN_VIEW_SHARE);
}

/** Pages already measured, by their route: /cr/12 and /cr/14 are one page. */
const measured = new Set<string>();
let pagesMeasured = 0;
/** every page found too wide, said together at the end so one run shows them all */
const tooWide: string[] = [];

const routeOf = (pathname: string): string => pathname.replace(/\d+/g, ':n');

/**
 * Measures the page now shown at each screen width (and, for a printed page, in print at A4), the
 * first time the run comes to its route; what is wider than the page is kept for the end of the run.
 */
export async function checkWidths(page: Page, state?: string): Promise<void> {
  const pathname = new URL(page.url()).pathname;
  // a document's comparison is laid out apart from a workbook's: measured as a page of its own
  const ofDocument = (await page.$('[data-testid="doc-page"]')) !== null;
  // a state a flow names (a dialog open, a long refusal shown) is measured apart from its page
  const route = `${routeOf(pathname)}${ofDocument ? ' (document)' : ''}${state ? `, ${state}` : ''}`;
  if (measured.has(route)) return;
  measured.add(route);
  const viewport = page.viewport();
  if (!viewport) return;
  const problems: string[] = [];
  try {
    for (const width of SCREEN_WIDTHS) {
      await page.setViewport({ ...viewport, width });
      await sleep(SETTLE_MS);
      for (const found of await overflows(page)) problems.push(`at ${width} px, ${found}`);
    }
    if (PRINTED.some((printed) => printed.test(pathname))) {
      await page.emulateMediaType('print');
      await page.setViewport({ ...viewport, width: A4_CONTENT_PX });
      await sleep(SETTLE_MS);
      for (const found of await overflows(page)) problems.push(`in print on A4, ${found}`);
      await page.emulateMediaType('screen');
    }
  } finally {
    await page.setViewport(viewport);
    await sleep(SETTLE_MS);
  }
  if (problems.length)
    tooWide.push(`${pathname}${state ? ` (${state})` : ''}: ${problems.join('; ')}`);
  pagesMeasured += 1;
}

/** Banners already measured, by their test id (or their first words, when they have none). */
const bannersMeasured = new Set<string>();

/**
 * Measures the page again, once for each banner the run has not yet seen on screen: a banner comes
 * and goes with what happens on a page (a draft moved, a save refused), so measuring a page only
 * when it is first opened never met it. The "draft moved" banner was 3 px wide at 375 px. A banner
 * behind an open dialog is measured later, once the dialog has closed: the dialog covers the page
 * by design, and would be measured as a bar covering it.
 */
export async function checkBanners(page: Page): Promise<void> {
  const shown = await page.evaluate(() =>
    document.querySelector('dialog[open]')
      ? []
      : [...document.querySelectorAll('.banner')]
          .filter((banner) => banner.getClientRects().length > 0)
          .map(
            (banner) =>
              banner.getAttribute('data-testid') ??
              `“${(banner.textContent ?? '').trim().slice(0, 40)}”`,
          ),
  );
  for (const name of shown) {
    if (bannersMeasured.has(name)) continue;
    bannersMeasured.add(name);
    await checkWidths(page, `with the banner ${name}`);
  }
}

/** Said once at the end of the run: how many pages were measured, and that none was too wide; throws naming every one that was. */
export function widthsChecked(): void {
  if (tooWide.length)
    throw new Error(
      `${tooWide.length} of ${pagesMeasured} pages are wider than the page:\n  ${tooWide.join('\n  ')}`,
    );
  ok(
    `${pagesMeasured} pages measured at ${SCREEN_WIDTHS.join(' and ')} px (and comparisons and evidence packs in print on A4): nothing wider than the page`,
  );
}
