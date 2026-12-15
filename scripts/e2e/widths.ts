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

/** What runs past the page or past its container, at the width the page has now. */
async function overflows(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    const found: string[] = [];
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
  });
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
export async function checkWidths(page: Page): Promise<void> {
  const pathname = new URL(page.url()).pathname;
  // a document's comparison is laid out apart from a workbook's: measured as a page of its own
  const ofDocument = (await page.$('[data-testid="doc-page"]')) !== null;
  const route = `${routeOf(pathname)}${ofDocument ? ' (document)' : ''}`;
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
  if (problems.length) tooWide.push(`${pathname}: ${problems.join('; ')}`);
  pagesMeasured += 1;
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
