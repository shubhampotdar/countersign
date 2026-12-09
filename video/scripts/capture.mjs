/**
 * Records the footage: the shot list, one function per chapter. Each step clicks or types in the
 * private copy of the app for real and names the narration line it belongs to (ids from narration.json);
 * build-timeline.mjs turns those into times. The browser driver is in lib/recorder.mjs.
 *
 * Writes work/capture/fNNNN.jpg (full-page screenshots at 2x) and work/capture/manifest.json.
 *
 *   node scripts/capture.mjs     (needs the copy running and prepared: app.mjs start, prepare.mjs)
 *
 * Selectors are the app's data-testid attributes where it has them. Change request ids come from
 * work/prepared.json, because the seed does not promise fixed ids.
 */
import { mkdirSync, rmSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { BASE, CHROME, WORK, loadPuppeteer, readJson, requireTools } from './lib/config.mjs';
import { DEVICE_SCALE, VIEWPORT, createRecorder, full } from './lib/recorder.mjs';

const OUT = path.join(WORK, 'capture');
const PAGE_TIMEOUT_MS = 20_000;
const SLOW_TIMEOUT_MS = 30_000; // conflict resolution and merges recalculate whole workbooks
/** The top-right corner of the screen, where the person menu opens. */
const PERSON_MENU = { x: 860, y: 0, w: 580, h: 330 };

const ids = readJson(path.join(WORK, 'prepared.json'));
let r; // the recorder, set in main()

// ------------------------------------------------------------------ framing used across chapters
const diffRegion = () => r.union(['.diff-toolbar', '.diff-layout'], 8);
const inspectorZoom = (cell) => () => r.union(['[data-testid="inspector"]', cell], 16);
const pane = (i) => () => r.box(`.diff-layout > .pane:nth-child(${i})`, 2);
const valboxes = () =>
  r.union(
    ['[data-testid="inspector"] .valbox.before', '[data-testid="inspector"] .valbox.after'],
    6,
  );
const changeItem = (text) => r.byText('[data-testid="change-item"]', text);
const mergeBox = () => r.box('[data-testid="merge-box"]', 30);
const mergeBoxHl = async () => [await r.box('[data-testid="merge-box"]', 3)];

async function intro() {
  // the workspace and its change requests
  await r.go(`/w/${ids.harborWorkspace}`, 'elena');
  await r.look('i3', { view: full(), at: 0 });
  await r.click('i3', '[data-testid="tab-requests"]', {
    view: full(),
    at: 0.45,
    // the selector first: it waits until the rows are on screen
    hl: async () => {
      const rows = [
        '[data-testid="request-row"]',
        ...(await r.page.$$('[data-testid="request-row"]')),
      ];
      return [await r.union(rows, 6)];
    },
  });
  const row = await r.byText('[data-testid="request-row"]', 'Refinance case');
  await r.click('i4', await row.$('a'), { view: full(), at: 0.15, wait: 800 });
}

async function tour() {
  // the Changes screen of the refinance case: list, sheet, cell details
  await r.look('t1', {
    view: full(),
    at: 0,
    hl: async () => [await r.box('[data-testid="cr-title-h"]', 6)],
  });
  await r.click('t1', '[data-testid="tab-changes"]', { view: full(), at: 0.75 });
  await r.look('t2', {
    reuse: true,
    view: full(),
    hl: async () => [await r.box('.sub', 4)],
    at: 0.1,
  });
  await r.look('t3', { reuse: true, view: diffRegion, at: 0.1 });
  await r.look('t4', { reuse: true, view: diffRegion, hl: pane(1), at: 0.05 });
  await r.look('t5', { reuse: true, view: diffRegion, hl: pane(2), at: 0.05 });
  await r.look('t6', { reuse: true, view: diffRegion, hl: pane(3), at: 0.05 });
  await r.click('t7', await changeItem('Loan-to-value'), {
    view: diffRegion,
    at: 0.55,
    hl: async () => [await r.box('td[data-k="new:11:2"]', 3)],
  });
  await r.look('t8', {
    reuse: true,
    view: inspectorZoom('td[data-k="new:11:2"]'),
    hl: valboxes,
    at: 0.05,
  });
  await r.click('t9', await changeItem('Interest rate'), {
    view: diffRegion,
    at: 0.2,
    hl: async () => [await r.box('td[data-k="new:13:2"]', 3), await valboxes()],
  });
  await r.look('t10', {
    reuse: true,
    view: diffRegion,
    hl: async () => [await r.box('.sheet-tabs', 2)],
    at: 0.05,
  });
  await r.click('t11', await changeItem('Coastal Title'), {
    view: diffRegion,
    at: 0.25,
    hl: async () => [
      await r.box('.grid-wrap td.sel, .grid-wrap td.selected, td[data-k="new:5:6"]', 3),
      await r.box('.sheet-tab.active', 2),
    ],
  });
}

async function kinds() {
  // the seeded "Every kind of change" request: filter chips, one example of each kind, Previous / Next
  const chip = (k) => `[data-testid="kind-filter"] [data-kind="${k}"]`;
  const listItem = (text) => r.byText('[data-testid="change-list"] .chg', text);
  const selCell = () => r.box('.grid-wrap td.sel', 3);
  const rowOf = (text) => async () => r.box(await r.byText('.grid-wrap tr', text), 2);
  /** an inserted or deleted column: its header down to the bottom of the visible grid */
  const colBand = (axis) => async () => {
    const b = await r.box(`.grid-wrap th[data-axis="${axis}"]`);
    const g = await r.box('.grid-wrap');
    const t = await r.box('.grid-wrap table');
    return { x: b.x - 2, y: b.y - 2, w: b.w + 4, h: Math.min(g.y + g.h, t.y + t.h) - b.y + 4 };
  };
  /** the top of the grid with its header, short enough to zoom in on a row or column */
  const gridTop = async () => {
    const g = await r.box('.grid-wrap');
    return { x: g.x, y: g.y - 40, w: g.w, h: Math.min(g.h, 470) + 40 };
  };

  await r.go(`/cr/${ids.everyKind}/changes`, 'elena');
  await r.look('k1b', { view: diffRegion, at: 0 });
  await r.look('k1b', {
    reuse: true,
    view: diffRegion,
    hl: async () => [await r.box('[data-testid="kind-filter"]', 6)],
    at: 0.6,
  });

  // 1. input
  await r.click('k1c', chip('input'), { view: diffRegion, at: 0.1, hl: pane(1) });
  await r.click('k1c', await changeItem('Vacancy'), { view: diffRegion, at: 0.42 });
  await r.look('k1c', {
    reuse: true,
    view: inspectorZoom('.grid-wrap td.sel'),
    hl: async () => [await selCell(), await valboxes()],
    at: 0.7,
  });

  // 2. formula (a chip clicked again turns its filter off)
  await r.click('k2b', chip('input'), { view: diffRegion, at: 0.02 });
  await r.click('k2b', chip('formula'), { view: diffRegion, at: 0.14, hl: pane(1) });
  await r.click('k2b', await changeItem('Going-in cap rate'), { view: diffRegion, at: 0.36 });
  await r.look('k2b', {
    reuse: true,
    view: () => r.box('[data-testid="inspector"]', 10),
    hl: async () => [
      await r.box('[data-testid="inspector"] .valbox.before .f', 2),
      await r.box('[data-testid="inspector"] .valbox.after .f', 2),
    ],
    at: 0.56,
  });
  await r.click('k2c', await changeItem('Management fee'), {
    view: diffRegion,
    at: 0.12,
    wait: 700,
    hl: async () => [
      await r.box(await changeItem('Management fee'), 3),
      await r.box('[data-testid="run-note"]', 4),
    ],
  });

  // 3. recalculated: folded away in the list until opened
  await r.click('k3b', chip('formula'), { view: diffRegion, at: 0.02 });
  const firstRecalc = async () => (await r.page.$$('[data-testid="recalc-toggle"]'))[0];
  await r.click('k3b', await firstRecalc(), { view: diffRegion, at: 0.28 });
  const firstRecalcItem = () =>
    r.page.evaluateHandle(() => {
      let e = document.querySelector('[data-testid="recalc-toggle"]').nextElementSibling;
      while (e && e.getAttribute('data-testid') !== 'change-item') e = e.nextElementSibling;
      return e;
    });
  await r.click('k3b', await firstRecalcItem(), { view: diffRegion, at: 0.55 });
  await r.look('k3b', {
    reuse: true,
    view: inspectorZoom('.grid-wrap td.sel'),
    hl: async () => [
      await r.box(await r.byText('[data-testid="inspector"] .small', 'formula is unchanged'), 5),
    ],
    at: 0.8,
  });
  const highlightToggle = () => r.byText('label.toggle', 'Highlight recalculated');
  const grid = async () => [await r.box('.grid-wrap', 0)];
  await r.click('k3c', await highlightToggle(), { view: diffRegion, at: 0.15, hl: grid });
  await r.click('k3c', await highlightToggle(), { view: diffRegion, at: 0.55, hl: grid });

  // 4. inserted rows, then an inserted column
  await r.click('k4b', chip('rowsInserted'), { view: diffRegion, at: 0.08 });
  await r.click('k4b', await listItem('Embarcadero Hand Surgery'), { view: diffRegion, at: 0.32 });
  await r.look('k4b', {
    reuse: true,
    view: gridTop,
    hl: rowOf('Embarcadero Hand Surgery'),
    at: 0.55,
  });
  await r.click('k4c', chip('rowsInserted'), { view: diffRegion, at: 0.02 });
  await r.click('k4c', chip('colsInserted'), { view: diffRegion, at: 0.2 });
  await r.click('k4c', await listItem('Parking spaces'), { view: diffRegion, at: 0.45 });
  await r.look('k4c', { reuse: true, view: gridTop, hl: colBand('inserted'), at: 0.7 });

  // 5. a deleted row, then a deleted column
  await r.click('k5b', chip('colsInserted'), { view: diffRegion, at: 0.0 });
  await r.click('k5b', chip('rowsDeleted'), { view: diffRegion, at: 0.12 });
  await r.click('k5b', await listItem('Lombard'), { view: diffRegion, at: 0.26 });
  await r.look('k5b', { reuse: true, view: gridTop, hl: rowOf('Lombard'), at: 0.45 });
  await r.click('k5c', chip('rowsDeleted'), { view: diffRegion, at: 0.0 });
  await r.click('k5c', chip('colsDeleted'), { view: diffRegion, at: 0.25 });
  await r.click('k5c', await listItem('Column deleted'), { view: diffRegion, at: 0.5 });
  await r.look('k5c', { reuse: true, view: gridTop, hl: colBand('deleted'), at: 0.85 });

  // the other flags: typed-over formulas, formatting, sheets added / removed / renamed
  await r.click('k6', chip('colsDeleted'), { view: diffRegion, at: 0.0 });
  const otherChips = ['hardcoded', 'format', 'sheetsAdded', 'sheetsRemoved', 'sheetsRenamed'].map(
    chip,
  );
  await r.look('k6', {
    reuse: true,
    view: () => r.box('[data-testid="kind-filter"]', 30),
    hl: async () => [await r.union(otherChips, 4)],
    at: 0.25,
  });
  await r.click('k6', chip('sheetsAdded'), { view: diffRegion, at: 0.75 });
  await r.click('k6', await listItem('Tenant Credit'), {
    view: diffRegion,
    at: 0.92,
    hl: async () => [
      await r.box('[data-testid="sheet-banner"]', 4),
      await r.box('.sheet-tab.active', 2),
    ],
  });

  // Previous / Next
  await r.click('k7', chip('sheetsAdded'), { view: diffRegion, at: 0.0 });
  const navBox = async () => [await r.box('.nav-box', 4)];
  for (const at of [0.35, 0.6, 0.85]) {
    await r.click('k7', '[data-testid="nav-next"]', { view: diffRegion, at, hl: navBox });
  }
}

async function outputs() {
  // back on the refinance case: outputs before and after, "Driven by" under each, "Moved by" on a cell
  await r.go(`/cr/${ids.refinance}/changes`, 'elena');
  const impactView = () => r.box('.card.impact', 10);
  const drivers = async (i) => (await r.page.$$('[data-testid="output-drivers"]'))[i];
  const IRR = 0; // rows of the outputs table, in the app's order
  const NOI = 3;
  const DSCR = 4;
  await r.look('o1', { view: full(), hl: async () => [await r.box('.card.impact', 2)], at: 0.35 });
  await r.look('o2', {
    reuse: true,
    view: impactView,
    hl: async () => [await r.box(await r.byText('.card.impact tr', 'Levered IRR'), 0)],
    at: 0.05,
  });
  await r.look('o3', {
    reuse: true,
    view: impactView,
    hl: async () => [await r.box(await drivers(IRR), 4)],
    at: 0.15,
  });
  await r.look('o4', {
    reuse: true,
    view: impactView,
    hl: async () => [await r.box(await drivers(NOI), 4)],
    at: 0.05,
  });
  await r.look('o4', {
    reuse: true,
    view: impactView,
    hl: async () => [await r.box(await drivers(DSCR), 4)],
    at: 0.62,
  });
  // NOI's only driver: the click lands on that edit in the diff
  await r.click('o5', await (await drivers(NOI)).$('[data-testid="output-driver"]'), {
    view: diffRegion,
    at: 0.32,
    wait: 800,
    after: async () => {
      await r.page.waitForSelector('[data-testid="cell-feeds"]', { visible: true });
      await r.settle(300);
    },
    hl: async () => [
      await r.box('.grid-wrap td.sel', 3),
      await r.box('[data-testid="cell-feeds"]', 4),
    ],
  });
  await r.look('o5', {
    reuse: true,
    view: inspectorZoom('.grid-wrap td.sel'),
    hl: async () => [await r.box('[data-testid="cell-feeds"]', 4)],
    at: 0.85,
  });
  // the recalculated IRR cell on the Returns sheet
  const irrCell = 'td[data-k="new:11:2"]';
  await r.click('o6', '[data-testid="sheet-tab-Returns"]', { view: diffRegion, at: 0.3 });
  await r.click('o6', irrCell, {
    view: diffRegion,
    at: 0.5,
    after: () => r.page.waitForSelector('[data-testid="cell-drivers"]', { visible: true }),
  });
  await r.look('o6', {
    reuse: true,
    view: inspectorZoom(irrCell),
    hl: async () => [await r.box('[data-testid="cell-drivers"]', 4)],
    at: 0.75,
  });
  await r.look('o7', {
    reuse: true,
    view: impactView,
    hl: async () => [await r.box('[data-testid="impact-rule"]', 4)],
    at: 0.3,
  });
}

async function review() {
  // conversation, checks, approval, conflicts, merge
  await r.click('r1', await r.byText('.tabs a.tab', 'Conversation'), { view: full(), at: 0.1 });
  await r.look('r1', {
    reuse: true,
    view: full(),
    hl: async () => [await r.box(await r.byText('.tl-item', 'Pacific Western quoted'), 2)],
    at: 0.35,
  });
  await r.look('r1', {
    reuse: true,
    view: full(),
    hl: async () => [await r.box(await r.byText('.sidebar-section', 'Reviewers'), 4)],
    at: 0.7,
  });
  const checksView = () => r.box('[data-testid="checks-card"]', 60);
  await r.look('r2', {
    reuse: true,
    view: checksView,
    hl: async () => [await r.box('[data-testid="checks-card"]', 3)],
    at: 0.1,
  });

  // a failing check that blocks the merge, on the seeded "typed over" request
  await r.go(`/cr/${ids.typedOver}`, 'elena');
  await r.look('r2b', {
    view: checksView,
    hl: async () => [
      await r.box(
        await r.byText('[data-testid="checks-card"] div', ['No formulas replaced', 'overwritten']),
        4,
      ),
    ],
    at: 0.25,
  });
  await r.look('r2b', { reuse: true, view: mergeBox, hl: mergeBoxHl, at: 0.7 });

  // back to the refinance case: Sarah approves through the person menu
  await r.go(`/cr/${ids.refinance}`, 'elena');
  await r.look('r3', { view: mergeBox, hl: mergeBoxHl, at: 0.1 });
  await r.click('r4', '[data-testid="user-switcher"]', { view: PERSON_MENU, at: 0.05 });
  await r.click('r4', '[data-testid="as-sarah"]', { view: PERSON_MENU, at: 0.35, wait: 900 });
  await r.click('r4', '[data-testid="approve"]', { view: full(), at: 0.7, wait: 1200 });
  await r.click('r4', '[data-testid="submit-review"]', { view: full(), at: 1.0, wait: 900 });

  // two conflicts with Main: keep Main's deletion, type a new rate
  await r.look('r5', { view: mergeBox, hl: mergeBoxHl, at: 0.0 });
  await r.click('r5', '[data-testid="resolve-conflicts"]', {
    view: full(),
    at: 0.62,
    wait: 900,
    after: async () => {
      await r.page.waitForSelector('[data-testid="conflict"]', {
        visible: true,
        timeout: SLOW_TIMEOUT_MS,
      });
      await r.settle(600);
    },
  });
  const conflicts = () => r.page.$$('[data-testid="conflict"]');
  const second = async () => r.box((await conflicts())[1], 12);
  await r.click('r6', await (await conflicts())[0].$('[data-testid="option-delete"]'), {
    view: async () => r.union(await conflicts(), 12),
    at: 0.3,
  });
  await r.click('r6', await (await conflicts())[1].$('[data-testid="custom-input"]'), {
    view: second,
    at: 0.62,
  });
  await r.selectAll();
  await r.type('r6', '6.15%', { chunk: 1, at: 0.8, dur: 1.0, view: second });
  await r.page.waitForFunction(() => document.body.innerText.includes('2 of 2 decided'));
  await r.settle(800);
  await r.look('r7', {
    view: () => r.box('[data-testid="merge-impact"]', 12),
    hl: async () => [await r.box('[data-testid="merge-impact"]', 2)],
    at: 0.05,
  });
  await r.click('r8', '[data-testid="complete-merge"]', { view: full(), at: 0.15, wait: 1500 });
  await mergeVerified('r8', 0.45);
}

async function comment() {
  // a comment on a changed formula, on the seeded "Fix exit value" request
  await r.go(`/cr/${ids.exitValue}/changes`, 'elena');
  const zoom = inspectorZoom('.grid-wrap td.sel');
  await r.look('c1', { view: diffRegion, at: 0 });
  await r.click('c1', await changeItem('Gross sale price'), { view: diffRegion, at: 0.6 });
  await r.click('c1', '[data-testid="inspector"] [data-testid="new-comment"]', {
    view: diffRegion,
    at: 0.9,
  });
  await r.type('c1', 'Should the exit use year-11 NOI before or after the Pine Street renewal?', {
    chunk: 5,
    at: 1.0,
    dur: 2.4,
    view: zoom,
  });
  await r.click('c2', '[data-testid="post-comment"]', {
    view: zoom,
    at: 0.05,
    wait: 700,
    hl: async () => [await r.box('[data-testid="thread"]', 4)],
  });
  await r.click('c2', await r.byText('.tabs a.tab', 'Conversation'), {
    view: full(),
    at: 0.6,
    wait: 700,
  });
  const thread = () => r.byText('[data-testid="thread"]', 'Pine Street renewal');
  await r.look('c2', {
    reuse: true,
    view: async () => r.box(await thread(), 80),
    hl: async () => [await r.box(await thread(), 4)],
    at: 0.75,
  });
}

async function lease() {
  // the lease change request made by prepare.mjs, reviewed by David
  await r.go(`/cr/${ids.leaseCr}`, 'david');
  await r.look('l1', {
    view: full(),
    at: 0.05,
    hl: async () => [await r.box('[data-testid="cr-title-h"]', 6)],
  });
  await r.look('l1', {
    reuse: true,
    view: full(),
    at: 0.6,
    hl: async () => [await r.box(await r.byText('.sidebar-section', 'Reviewers'), 4)],
  });
  await r.click('l2', '[data-testid="tab-changes"]', { view: full(), at: 0.1 });
  await r.look('l2', {
    reuse: true,
    view: full(),
    hl: async () => [
      await r.box(
        '.diff-layout > .pane:last-child, .doc-layout > .pane:last-child, [data-testid="doc-change-item"]',
        2,
      ),
    ],
    at: 0.55,
  });
  const selected = () => r.box('.blk.sel', 8);
  await r.click('l3', '[data-testid="doc-change-item"]', { view: full(), at: 0.08, wait: 700 });
  await r.look('l3', { reuse: true, view: () => r.box('.blk.sel', 40), hl: selected, at: 0.3 });
  await r.click('l4', '[data-testid="blk-inserted"]', {
    view: () => r.box('[data-testid="blk-inserted"]', 70),
    at: 0.1,
    hl: selected,
  });
  await r.click('l5', '[data-testid="blk-deleted"]', {
    view: () => r.box('[data-testid="blk-deleted"]', 70),
    at: 0.1,
    hl: selected,
  });
  const insurance = () => r.byText('[data-testid="blk-modified"]', 'umbrella');
  await r.click('l6', await insurance(), {
    view: async () => r.box(await insurance(), 70),
    at: 0.1,
    hl: selected,
  });
  await r.click('l7', '[data-testid="mode-sbs"]', { view: full(), at: 0.1, wait: 600 });
  await r.click('l8', '[data-testid="mode-inline"]', { view: full(), at: 0.0, wait: 600 });
  await r.click('l8', '[data-testid="blk-inserted"]', { view: full(), at: 0.25, wait: 600 });
  const paragraphAndComment = () => r.union(['.blk.sel', '[data-testid="doc-inspector"]'], 12);
  await r.click('l8', '[data-testid="doc-inspector"] [data-testid="new-comment"]', {
    view: paragraphAndComment,
    at: 0.6,
  });
  await r.type('l8', 'One month is light for a dental build-out. Ask for two.', {
    chunk: 4,
    at: 0.75,
    dur: 2.4,
    view: paragraphAndComment,
  });
  await r.click('l8', '[data-testid="post-comment"]', {
    view: paragraphAndComment,
    at: 1.0,
    wait: 700,
    hl: async () => [await r.box('[data-testid="thread"]', 4)],
  });
  await r.click('l9', '[data-testid="approve"]', { view: full(), at: 0.1, wait: 1200 });
  await r.click('l9', '[data-testid="submit-review"]', { view: full(), at: 0.7, wait: 900 });
  await r.click('l10', await r.byText('.tabs a.tab', 'Conversation'), {
    view: full(),
    at: 0.0,
    wait: 700,
  });
  await r.page.waitForFunction(
    () => !document.querySelector('[data-testid="merge-button"]')?.disabled,
  );
  await r.click('l10', '[data-testid="merge-button"]', { view: mergeBox, at: 0.3, wait: 1500 });
  await mergeVerified('l10', 0.6);
}

/** After a merge: wait for the app's read-back check, then frame its result. */
async function mergeVerified(line, at) {
  await r.page.waitForSelector('[data-testid="merge-verified"]', { timeout: SLOW_TIMEOUT_MS });
  await r.settle(400);
  await r.look(line, {
    view: () => r.box('[data-testid="merge-verified"]', 60),
    hl: async () => [await r.box('[data-testid="merge-verified"]', 4)],
    at,
  });
}

/**
 * Toasts are fixed to the viewport, which a full-page screenshot cannot place, so they are hidden; the
 * screens show the result anyway. The text caret is hidden so typing frames do not flicker.
 */
const HIDE_TOASTS_AND_CARET = '.toasts{display:none!important} *{caret-color:transparent}';

async function main() {
  requireTools(['chrome', 'puppeteer']);
  rmSync(OUT, { recursive: true, force: true });
  mkdirSync(OUT, { recursive: true });
  const browser = await loadPuppeteer().launch({
    executablePath: CHROME,
    headless: true,
    defaultViewport: { ...VIEWPORT, deviceScaleFactor: DEVICE_SCALE },
  });
  const page = await browser.newPage();
  page.setDefaultTimeout(PAGE_TIMEOUT_MS);
  page.on('pageerror', (e) => console.error('page error:', e.message));
  await page.evaluateOnNewDocument((css) => {
    document.addEventListener('DOMContentLoaded', () => {
      const s = document.createElement('style');
      s.textContent = css;
      document.head.appendChild(s);
    });
  }, HIDE_TOASTS_AND_CARET);
  r = createRecorder(page, { outDir: OUT, base: BASE });
  try {
    for (const chapter of [intro, tour, kinds, outputs, review, comment, lease]) await chapter();
  } finally {
    // written even after a failure, so the steps recorded so far can be inspected
    const manifest = {
      view: VIEWPORT,
      dsf: DEVICE_SCALE,
      base: BASE,
      capturedAt: new Date().toISOString(),
      steps: r.steps,
    };
    writeFileSync(path.join(OUT, 'manifest.json'), JSON.stringify(manifest, null, 1));
    await browser.close();
  }
  console.log(
    `captured ${r.steps.length} steps, ${r.shotCount()} screenshots in ${path.relative(process.cwd(), OUT)}`,
  );
}

await main();
