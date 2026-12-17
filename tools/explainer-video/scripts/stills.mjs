/**
 * Takes the still screenshots in the repository's docs/images/ from the private copy of the app, one
 * function per picture, so a re-take changes only what changed in the app:
 *
 *  - Each picture is cut to what it shows, at 2x: as wide as one element (`frame`), from the top of
 *    another (`at`) to the bottom of a third (`through`), with MARGIN around, so nothing is cut at
 *    the side and no fixed height leaves a half row or an empty band.
 *  - The language and time zone are fixed and no time of the recording shows (lib/steady.mjs).
 *  - No pointer, caret or toast.
 *
 * Some pictures need the refinance request (#4) before its merge and some after it, and the
 * merge-conflict GIF makes that merge, so they are taken in two phases around it (a picture that does
 * not show that request can be taken in either):
 *
 *   node scripts/stills.mjs --phase before [name ...]
 *   node scripts/stills.mjs --phase after [name ...]
 *
 * (needs the copy running and prepared: app.mjs start, prepare.mjs --readme). `npm run readme` does
 * the whole sequence on a freshly seeded copy.
 */
import { mkdirSync } from 'node:fs';
import path from 'node:path';
import { parseArgs } from 'node:util';
import {
  APP_DIR,
  BASE,
  CHROME,
  WORK,
  loadPuppeteer,
  readJson,
  requireTools,
} from './lib/config.mjs';
import { draftParagraphs, get, replaceWords } from './lib/api.mjs';
import { actInPage } from './lib/demo.mjs';
import { LOCALE, STAND_IN, dressPage, steadyTimes, unsteadyTimes } from './lib/steady.mjs';

const IMAGES = path.join(APP_DIR, 'docs/images');
const VIEWPORT = { width: 1280, height: 900, deviceScaleFactor: 2 };
const PHONE = { width: 375, height: 812, deviceScaleFactor: 2, isMobile: true, hasTouch: true };
const MARGIN = 16; // around the element a picture is cut at
const WAIT_MS = 20_000;
const SLOW_MS = 30_000; // merges and merge previews recalculate whole workbooks
const SETTLE_MS = 400;
const FIND_WORD = 'health'; // as in the find-in-sheet GIF

const ids = readJson(path.join(WORK, 'prepared.json'));
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/** Page CSS for a still: nothing that moves or depends on when it was taken. */
const STILL_CSS = `
  .toasts, #__ptr { display: none !important; }
  * { caret-color: transparent !important; animation: none !important; transition: none !important; }
`;

let page; // the page of the picture being taken

async function settle(ms = SETTLE_MS) {
  try {
    await page.waitForNetworkIdle({ idleTime: 250, timeout: 8_000 });
  } catch {
    // a long poll keeps the network busy; the fixed wait is enough then
  }
  await sleep(ms);
}

async function go(p, user = 'elena') {
  await page.goto(`${BASE}/`, { waitUntil: 'domcontentloaded' });
  await actInPage(page, user);
  await page.goto(`${BASE}${p}`, { waitUntil: 'networkidle0' });
  await settle();
}

/** The first element matching `selector` whose text contains `text`. */
async function withText(selector, text) {
  for (const h of await page.$$(selector)) {
    if ((await h.evaluate((e) => e.innerText)).includes(text)) return h;
  }
  throw new Error(`no ${selector} containing "${text}"`);
}

const wait = (selector, timeout = WAIT_MS) =>
  page.waitForSelector(selector, { visible: true, timeout });

/** The grid scrolled back to its first column, where a jump to a cell may have moved it sideways. */
const gridToColumnA = () =>
  page.evaluate(() => {
    for (const grid of document.querySelectorAll('.grid-wrap')) grid.scrollLeft = 0;
  });

/** The refinance request's state, which decides the phase its pictures belong to. */
async function refinanceMerged() {
  const cr = await get(`/change-requests/${ids.refinance}`, 'elena');
  return cr.cr.status === 'merged';
}

/**
 * Each picture: the page and what to do on it, and where it is cut (all selectors):
 *  - `frame`: the element whose sides are the picture's (default: `at`'s nearest `.page`);
 *  - `at`: the element whose top is the picture's (less `above` px, if given);
 *  - `through`: the element whose bottom is the picture's (default `at`; the last match, or match
 *    `nth`, counted from 0), plus `below` px if given;
 *  - `refinance`: 'open' or 'merged', for a picture of the refinance request, which must be in that
 *    state (see the phases above).
 */
const GRID_PAGE = { at: '[data-testid="kind-filter"]', through: '.sheet-tabs' };
const STILLS = {
  conflicts: {
    refinance: 'open',
    at: '[data-testid="conflict"]',
    frame: '[data-testid="conflict"]',
    through: '[data-testid="conflict"]',
    async show() {
      await go(`/cr/${ids.refinance}/merge`);
      await wait('[data-testid="conflict"]', SLOW_MS);
    },
  },
  'change-request': {
    at: '.ph',
    through: '[data-testid="summary-card"]',
    async show() {
      await go(`/cr/${ids.brightline}`);
      await wait('.card.impact');
      await wait('[data-testid="summary-card"]');
    },
  },
  'outputs-driven-by': {
    at: '.card.impact',
    frame: '.grid-2:has(.card.impact)', // the card and the request's side column
    through: '[data-testid="output-drivers"]',
    nth: 2, // three outputs
    async show() {
      await go(`/cr/${ids.everyKind}`);
    },
  },
  'workbook-diff': {
    ...GRID_PAGE,
    async show() {
      await go(`/cr/${ids.everyKind}/changes`);
      await wait('.grid-wrap td[data-k]'); // nothing selected until a change is chosen
    },
  },
  'formula-run': {
    ...GRID_PAGE,
    async show() {
      await go(`/cr/${ids.everyKind}/changes`);
      await (await withText('[data-testid="change-item"]', 'Management fee')).click();
      await wait('.grid-wrap td.sel');
      await settle();
      await gridToColumnA(); // the run starts in column B, beside its labels
    },
  },
  'rows-inserted-and-deleted': {
    ...GRID_PAGE,
    async show() {
      await go(`/cr/${ids.everyKind}/changes?sheet=Rent%20Roll&r=14&c=1`);
      await wait('.grid-wrap td.sel');
    },
  },
  'moved-paragraph': {
    at: '[data-testid="changes-shown"]', // from the line with the legend and Previous / Next
    frame: '[data-testid="changes-shown"]',
    through: '[data-testid="doc-inspector"] > .small.muted', // the line naming its new section
    async show() {
      await go(`/cr/${ids.purchaseAgreement}/changes`);
      await (await withText('[data-testid="doc-change-item"]', 'Paragraph moved')).click();
      await wait('[data-testid="moved-here"]');
      await settle(800);
      // the jump to it scrolls the window, which the picture puts back at its top; so the paragraph
      // is brought to the middle of the document's own box instead, which stays scrolled
      await page.evaluate(() => {
        const moved = document.querySelector('[data-testid="moved-here"]');
        let box = moved.parentElement;
        while (box && box.scrollHeight <= box.clientHeight + 1) box = box.parentElement;
        if (!box || box === document.documentElement || box === document.body)
          throw new Error('the document has no box of its own to scroll');
        const r = moved.getBoundingClientRect();
        const b = box.getBoundingClientRect();
        box.scrollTop += r.top - b.top - (b.height - r.height) / 2;
      });
      await settle(400);
    },
  },
  'returned-copy': {
    at: '.modal',
    frame: '.modal',
    async show() {
      await go(`/f/${ids.leaseFile}`);
      await page.click('[data-testid="place-copy"]');
      await wait('.modal .dropzone');
      const [chooser] = await Promise.all([
        page.waitForFileChooser({ timeout: WAIT_MS }),
        page.click('.modal .dropzone'),
      ]);
      await chooser.accept([path.join(APP_DIR, 'examples', 'Office Lease - tenant comments.docx')]);
      await wait('[data-testid="place-result"]', SLOW_MS);
    },
  },
  'copy-a-range': {
    ...GRID_PAGE,
    async show() {
      await go(`/cr/${ids.everyKind}/changes?sheet=Assumptions&r=1&c=1`);
      // A1:C6, widened with Shift and the arrow keys (a Shift-click would also select the page's text,
      // and the grid leaves a copy of chosen text to the browser)
      await page.click('td[data-k="new:1:1"]');
      await page.keyboard.down('Shift');
      for (const key of ['ArrowRight', 'ArrowRight', ...Array(5).fill('ArrowDown')])
        await page.keyboard.press(key);
      await page.keyboard.up('Shift');
      // the browser's own copy command, as Ctrl+C or Cmd+C gives on the grid
      await page.evaluate(() => document.execCommand('copy'));
      await page.waitForFunction(
        () =>
          document.querySelector('[data-testid="copy-note"]')?.textContent?.startsWith('Copied'),
        { timeout: WAIT_MS },
      );
      const ranged = await page.$$eval('.grid-wrap td.in-sel, .grid-wrap td.sel', (c) => c.length);
      if (ranged < 18) throw new Error(`the range A1:C6 shows ${ranged} cells, not 18`);
      await gridToColumnA();
    },
  },
  'find-on-a-phone': {
    viewport: PHONE,
    at: '[data-testid="find-bar"]',
    above: 54, // the sheet's name and how its rows were matched, above the bar
    frame: 'body',
    through: 'td[data-k="new:12:1"]',
    below: -MARGIN, // ending on the row's own line, not partway into the next
    async show() {
      await go(`/cr/${ids.everyKind}/changes?sheet=Rent%20Roll&r=1&c=1`);
      await page.click('button[aria-label="Find in this sheet"]');
      await wait('[data-testid="find-bar"] input');
      await page.type('[data-testid="find-bar"] input', FIND_WORD);
      await page.waitForFunction(
        () =>
          / of \d/.test(document.querySelector('[data-testid="find-count"]')?.textContent ?? ''),
        { timeout: WAIT_MS },
      );
      // the bar on one line, Close included (seventeenth web look)
      const lines = await page.$eval('[data-testid="find-bar"]', (bar) => {
        const middles = [...bar.querySelectorAll('input, button')].map((e) => {
          const r = e.getBoundingClientRect();
          return Math.round(r.top + r.height / 2);
        });
        return Math.max(...middles) - Math.min(...middles);
      });
      if (lines > 4) throw new Error(`the find bar wraps at 375 px (${lines} px between lines)`);
    },
  },
  'newer-version': {
    at: '[data-testid="newer-version"]',
    through: '[data-testid="tab-changes"]', // down to the tabs
    async show() {
      await go(`/cr/${ids.leaseCr}`);
      // a version saved while the page is open, as a colleague's would be
      // (from whichever rent the draft has, so a re-take saves a version too)
      const cr = await get(`/change-requests/${ids.leaseCr}`, 'marcus');
      const RENT = 'Tenant shall pay annual base rent';
      const { blocks } = await draftParagraphs(cr.draft.id);
      const from = blocks.find((t) => t.startsWith(RENT))?.match(/\$53\.\d\d/)?.[0];
      if (!from) throw new Error(`no $53 rent in the draft of #${ids.leaseCr}`);
      const to = from === '$53.25' ? '$53.75' : '$53.25';
      await replaceWords(
        cr.draft.id,
        [{ starts: RENT, from, to }],
        `Landlord comments: rent at ${to}`,
      );
      // the page asks for the newest version when its tab is shown again, as well as every 30 s
      await page.evaluate(() => document.dispatchEvent(new Event('visibilitychange')));
      await wait('[data-testid="newer-version"]');
    },
  },
  'merged-and-verified': {
    refinance: 'merged',
    at: '[data-testid="merge-box"]',
    frame: '[data-testid="merge-box"]',
    async show() {
      await go(`/cr/${ids.refinance}`);
      await wait('[data-testid="merge-verified"]');
    },
  },
  'evidence-pack': {
    refinance: 'merged',
    at: '[data-testid="evidence"]',
    frame: '[data-testid="evidence"]',
    through: '[data-testid="evidence-cells"] tbody tr',
    nth: 8, // the first nine cells changed
    below: -MARGIN, // ending on that row's own line
    async show() {
      await go(`/cr/${ids.refinance}/evidence`);
      await wait('[data-testid="evidence-selfcheck"]', SLOW_MS);
    },
  },
};

async function take(browser, name) {
  const still = STILLS[name];
  page = await browser.newPage();
  page.setDefaultTimeout(WAIT_MS);
  page.on('pageerror', (e) => console.error(`${name}: page error:`, e.message));
  await dressPage(page);
  await page.setViewport(still.viewport ?? VIEWPORT);
  await still.show();
  await page.addStyleTag({ content: STILL_CSS });
  await page.evaluate(() => document.fonts.ready);
  // the window back at its top, where a jump to a cell may have scrolled it: the sticky top bar then
  // covers nothing below it, and the picture is cut from the page, not the window
  await page.evaluate(() => window.scrollTo(0, 0));
  await page.evaluate(steadyTimes, STAND_IN);
  await sleep(SETTLE_MS);
  const left = await page.evaluate(unsteadyTimes);
  if (left.length) console.warn(`${name}: a time not steadied: ${left.join(' | ')}`);
  const clip = await page.evaluate(
    (s, margin) => {
      const one = (selector) => {
        const e = document.querySelector(selector);
        if (!e) throw new Error(`nothing matches ${selector}`);
        return e;
      };
      const page = (r) => ({
        left: r.left + window.scrollX,
        top: r.top + window.scrollY,
        right: r.right + window.scrollX,
        bottom: r.bottom + window.scrollY,
      });
      const at = one(s.at);
      const frame = page(
        (s.frame ? one(s.frame) : (at.closest('.page') ?? at)).getBoundingClientRect(),
      );
      const ends = [...document.querySelectorAll(s.through ?? s.at)];
      const end = s.nth === undefined ? ends.at(-1) : ends[s.nth];
      if (!end) throw new Error(`no ${s.through} number ${s.nth}`);
      const x = Math.max(0, Math.floor(frame.left - margin));
      const y = Math.max(
        0,
        Math.floor(page(at.getBoundingClientRect()).top - margin - (s.above ?? 0)),
      );
      const right = Math.min(document.documentElement.scrollWidth, Math.ceil(frame.right + margin));
      const bottom = Math.ceil(page(end.getBoundingClientRect()).bottom + margin + (s.below ?? 0));
      return { x, y, width: right - x, height: bottom - y };
    },
    {
      at: still.at,
      frame: still.frame,
      through: still.through,
      nth: still.nth,
      above: still.above,
      below: still.below,
    },
    MARGIN,
  );
  const file = path.join(IMAGES, `${name}.png`);
  // a picture taller than the window needs the page grown for the shot, but growing it resets the
  // scroll of boxes inside it (the document's), so it is grown only when the picture needs it
  const tall = clip.y + clip.height > page.viewport().height;
  await page.screenshot({ path: file, clip, captureBeyondViewport: tall });
  await page.close();
  console.log(`${name}.png: ${clip.width}x${clip.height} at 2x`);
}

async function main() {
  const { positionals, values } = parseArgs({
    allowPositionals: true,
    options: { phase: { type: 'string' }, help: { type: 'boolean', short: 'h' } },
  });
  if (values.help || !['before', 'after'].includes(values.phase ?? '')) {
    console.log(
      `usage: node scripts/stills.mjs --phase before|after [${Object.keys(STILLS).join(' | ')} ...]`,
    );
    if (!values.help) process.exitCode = 1;
    return;
  }
  const merged = await refinanceMerged();
  // the phase's own pictures: after the merge only those that need it, before it all the rest
  const inPhase = (n) => (STILLS[n].refinance === 'merged') === (values.phase === 'after');
  const names = positionals.length ? positionals : Object.keys(STILLS).filter(inPhase);
  const unknown = names.filter((n) => !STILLS[n]);
  if (unknown.length) throw new Error(`unknown still: ${unknown.join(', ')}`);
  // a picture of the refinance request must find it as it shows it, or it shows the wrong state
  const wrong = names.filter(
    (n) => STILLS[n].refinance && (STILLS[n].refinance === 'merged') !== merged,
  );
  if (wrong.length)
    throw new Error(
      merged
        ? `the refinance request is already merged, which ${wrong.join(', ')} must not show: reseed the copy (npm run readme)`
        : `the refinance request is not merged yet, which ${wrong.join(', ')} must show: record the merge-conflict GIF first`,
    );
  requireTools(['chrome', 'puppeteer']);
  mkdirSync(IMAGES, { recursive: true });
  const browser = await loadPuppeteer().launch({
    executablePath: CHROME,
    headless: true,
    args: [`--lang=${LOCALE}`],
  });
  try {
    await browser
      .defaultBrowserContext()
      .overridePermissions(BASE, [
        'clipboard-read',
        'clipboard-write',
        'clipboard-sanitized-write',
      ]);
    for (const name of names) await take(browser, name);
  } finally {
    await browser.close();
  }
}

await main();
