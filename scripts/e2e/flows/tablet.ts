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
  } finally {
    if (before) await ui.page.setViewport(before);
  }
}
