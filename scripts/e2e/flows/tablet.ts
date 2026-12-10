/**
 * Tablet widths: each main page at 768 and 1024 pixels wide fits the window, with nothing pushing
 * the page sideways (a pane may scroll inside itself, the page may not).
 */
import { assert, ok } from '../harness';
import type { Ui } from '../ui';

const WIDTHS = [768, 1024];
const TABLET_HEIGHT = 1024;
const PAGES = [
  { path: '/', name: 'home' },
  { path: '/w/1', name: 'workspace' },
  { path: '/f/1', name: 'file' },
  { path: '/cr/5', name: 'change request' },
  { path: '/cr/5/changes', name: 'workbook changes' },
  { path: '/cr/20/evidence', name: 'evidence pack' },
  { path: '/compare', name: 'compare' },
  { path: '/about', name: 'about' },
];

/** How far the page is wider than the window, and the widest element sticking out. */
function overflow(): { by: number; culprit: string } {
  const doc = document.documentElement;
  const by = doc.scrollWidth - doc.clientWidth;
  let culprit = '';
  let widest = doc.clientWidth;
  for (const element of document.querySelectorAll<HTMLElement>('body *')) {
    const right = element.getBoundingClientRect().right;
    if (right > widest + 1) {
      widest = right;
      culprit = `${element.tagName.toLowerCase()}.${[...element.classList].join('.')}`;
    }
  }
  return { by, culprit };
}

/** The sheet-tab strip: where it ends, and whether tabs that do not fit can be scrolled to. */
function sheetTabs(): { right: number; window: number; hidden: number; scrolls: boolean } | null {
  const strip = document.querySelector<HTMLElement>('.sheet-tabs');
  if (!strip) return null;
  return {
    right: strip.getBoundingClientRect().right,
    window: document.documentElement.clientWidth,
    hidden: strip.scrollWidth - strip.clientWidth,
    scrolls: ['auto', 'scroll'].includes(getComputedStyle(strip).overflowX),
  };
}

/** A workbook with many sheets at 768px: its tab strip stays in the window and scrolls (review of B5). */
async function manySheets(ui: Ui): Promise<void> {
  await ui.go('/cr/14/changes');
  await ui.page.waitForSelector('.sheet-tabs', { visible: true });
  const strip = await ui.page.evaluate(sheetTabs);
  assert(strip !== null, 'request 14 shows its sheet tabs');
  assert(
    strip.right <= strip.window + 1,
    `the sheet tabs end inside a 768px window (at ${Math.round(strip.right)}px)`,
  );
  assert(
    strip.hidden <= 0 || strip.scrolls,
    `sheet tabs that do not fit (${strip.hidden}px) can be scrolled to`,
  );
  ok(`at 768px the sheet tabs stay in the window${strip.hidden > 0 ? ', and scroll' : ''}`);
}

export async function tablet(ui: Ui): Promise<void> {
  console.log('\nTablet widths');
  const before = ui.page.viewport();
  try {
    for (const width of WIDTHS) {
      await ui.page.setViewport({ width, height: TABLET_HEIGHT });
      for (const page of PAGES) {
        await ui.go(page.path);
        await ui.page.waitForSelector('main h1, main [data-testid]', { visible: true });
        const { by, culprit } = await ui.page.evaluate(overflow);
        assert(by <= 1, `the ${page.name} page fits ${width}px (${by}px too wide: ${culprit})`);
      }
      ok(`every main page fits a ${width}px-wide window`);
    }
    await ui.page.setViewport({ width: 768, height: TABLET_HEIGHT });
    await ui.go('/cr/5/changes');
    await ui.shot('40-tablet-workbook-changes');
    await manySheets(ui);
  } finally {
    if (before) await ui.page.setViewport(before);
  }
}
