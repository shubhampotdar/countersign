/**
 * Records the footage: drives the private Countersign instance (port 4320) in Google Chrome with real clicks
 * and typing, and after every action saves a full-page screenshot at 2x (work/capture/fNNNN.jpg) plus the
 * page-coordinate boxes of what was clicked, what to zoom to and what to highlight (work/capture/manifest.json).
 *
 * Every step is tagged with the narration line it belongs to (ids from narration.json). build-timeline.mjs
 * turns steps into times; the renderer draws the pointer, camera moves and highlights from the boxes.
 *
 *   node scripts/capture.mjs            (the server must be running: node scripts/app.mjs start)
 */
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { APP, BASE, WORK } from './app.mjs';

const require = createRequire(path.join(APP, 'package.json'));
const puppeteer = require('puppeteer-core');
const CHROME = process.env.CHROME_PATH ?? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const OUT = path.join(WORK, 'capture');
const VIEW = { width: 1440, height: 810 };
const DSF = 2;
const ids = JSON.parse(readFileSync(path.join(WORK, 'prepared.json'), 'utf8'));

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
let page;
let n = 0;
const steps = [];
let lastImg = null;

// ------------------------------------------------------------------ geometry
async function box(target, pad = 0) {
  const h = typeof target === 'string' ? await page.waitForSelector(target, { visible: true, timeout: 15000 }) : target;
  const r = await h.evaluate((e) => { const b = e.getBoundingClientRect(); return { x: b.left + scrollX, y: b.top + scrollY, w: b.width, h: b.height }; });
  return { x: r.x - pad, y: r.y - pad, w: r.w + 2 * pad, h: r.h + 2 * pad };
}
async function union(targets, pad = 0) {
  const bs = [];
  for (const t of targets) bs.push(await box(t));
  const x0 = Math.min(...bs.map((b) => b.x)), y0 = Math.min(...bs.map((b) => b.y));
  const x1 = Math.max(...bs.map((b) => b.x + b.w)), y1 = Math.max(...bs.map((b) => b.y + b.h));
  return { x: x0 - pad, y: y0 - pad, w: x1 - x0 + 2 * pad, h: y1 - y0 + 2 * pad };
}
/** first element matching `sel` whose text includes `text` */
async function byText(sel, text, nth = 0) {
  await page.waitForFunction((s, t) => [...document.querySelectorAll(s)].some((e) => e.innerText.includes(t)), { timeout: 15000 }, sel, text);
  const hs = await page.$$(sel);
  const hits = [];
  for (const h of hs) { const t = await h.evaluate((e) => e.innerText); if (t.includes(text)) hits.push({ h, len: t.length }); }
  hits.sort((a, b) => a.len - b.len); // innermost match first; stable, so otherwise in document order
  if (!hits[nth]) throw new Error(`no ${sel} containing "${text}" (#${nth})`);
  return hits[nth].h;
}
const full = (y = 0) => ({ x: 0, y, w: VIEW.width, h: VIEW.height, full: true });

// ------------------------------------------------------------------ capture
async function settle(ms = 450) {
  try { await page.waitForNetworkIdle({ idleTime: 250, timeout: 8000 }); } catch {}
  await sleep(ms);
}
async function snap() {
  await page.evaluate(() => window.scrollTo(0, 0));
  await sleep(120);
  const file = `f${String(++n).padStart(4, '0')}.jpg`;
  await page.screenshot({ path: path.join(OUT, file), type: 'jpeg', quality: 90, fullPage: true, captureBeyondViewport: true });
  const docH = await page.evaluate(() => document.documentElement.scrollHeight);
  lastImg = { file, docH };
  return lastImg;
}
const resolve = async (v) => (typeof v === 'function' ? v() : v);
const list = async (v) => { const r = await resolve(v); return r == null ? [] : Array.isArray(r) ? r : [r]; };

/** a step that shows the current page (new screenshot), optionally moving the camera / highlighting */
async function look(line, o = {}) {
  const img = o.reuse && lastImg ? lastImg : await snap();
  steps.push({ line, img: img.file, docH: img.docH, view: await resolve(o.view), hl: await list(o.hl), at: o.at, desc: o.d });
}
/** move the pointer to an element, click it for real, wait for the app, screenshot the result */
async function click(line, target, o = {}) {
  const h = typeof target === 'string' ? await page.waitForSelector(target, { visible: true, timeout: 15000 }) : target;
  await h.evaluate((e) => e.scrollIntoView({ block: 'center', inline: 'nearest' }));
  await sleep(150);
  const b = await box(h);
  const pointer = { x: b.x + Math.min(b.w / 2, o.px ?? b.w / 2), y: b.y + b.h / 2 };
  const desc = (await h.evaluate((e) => (e.innerText || e.value || e.placeholder || e.getAttribute('data-testid') || e.tagName).replace(/\s+/g, ' ').trim())).slice(0, 70);
  await h.click(o.offset ? { offset: o.offset } : undefined);
  await settle(o.wait ?? 450);
  if (o.after) await o.after();
  const img = await snap();
  steps.push({ line, img: img.file, docH: img.docH, pointer, click: true, desc, view: await resolve(o.view), hl: await list(o.hl), at: o.at });
}
/** type into a focused field, a few characters per frame, so the text appears as it is typed */
async function type(line, text, o = {}) {
  const chunk = o.chunk ?? 4;
  const imgs = [];
  for (let i = 0; i < text.length; i += chunk) {
    await page.keyboard.type(text.slice(i, i + chunk), { delay: 10 });
    await sleep(40);
    imgs.push((await snap()).file);
  }
  await settle(o.wait ?? 300);
  const end = await snap();
  imgs.push(end.file);
  steps.push({ line, img: imgs[0], imgs, docH: end.docH, typing: true, desc: `type “${text}”`, dur: o.dur ?? Math.min(3.2, Math.max(1.2, text.length / 20)), view: await resolve(o.view), hl: await list(o.hl), at: o.at });
}
async function go(p, user) {
  if (user) {
    await page.goto(`${BASE}/`, { waitUntil: 'domcontentloaded' });
    await page.evaluate((u) => localStorage.setItem('countersign.user', u), user);
  }
  await page.goto(`${BASE}${p}`, { waitUntil: 'networkidle0' });
  await settle(500);
}

// ------------------------------------------------------------------ the shots
async function diffRegion() { return union(['.legend', '.diff-layout'], 8); }
const pane = (i) => async () => box(`.diff-layout > .pane:nth-child(${i})`, 2);

async function shots() {
  // ---------------------------------------------------------------- intro: the workspace and its change requests
  await go('/w/1', 'elena');
  await look('i3', { view: full(), at: 0 });
  await click('i3', '[data-testid="tab-requests"]', { view: full(), at: 0.45, hl: async () => [await union(['[data-testid="request-row"]'].concat(await page.$$('[data-testid="request-row"]')), 6)] });
  await click('i4', await (await byText('[data-testid="request-row"]', 'Refinance case')).$('a'), { view: full(), at: 0.15, wait: 800 });

  // ---------------------------------------------------------------- tour of /cr/4/changes
  await look('t1', { view: full(), at: 0, hl: async () => [await box('[data-testid="cr-title-h"]', 6)] });
  await click('t1', '[data-testid="tab-changes"]', { view: full(), at: 0.75 });
  await look('t2', { reuse: true, view: full(), hl: async () => [await box('.sub', 4)], at: 0.1 });
  await look('t3', { reuse: true, view: diffRegion, at: 0.1 });
  await look('t4', { reuse: true, view: diffRegion, hl: async () => [await pane(1)()], at: 0.05 });
  await look('t5', { reuse: true, view: diffRegion, hl: async () => [await pane(2)()], at: 0.05 });
  await look('t6', { reuse: true, view: diffRegion, hl: async () => [await pane(3)()], at: 0.05 });
  await click('t7', await byText('[data-testid="change-item"]', 'Loan-to-value'), { view: diffRegion, at: 0.55, hl: async () => [await box('td[data-k="new:11:2"]', 3)] });
  await look('t8', { reuse: true, view: async () => union(['[data-testid="inspector"]', 'td[data-k="new:11:2"]'], 16), hl: async () => [await union(['[data-testid="inspector"] .valbox.before', '[data-testid="inspector"] .valbox.after'], 6)], at: 0.05 });
  await click('t9', await byText('[data-testid="change-item"]', 'Interest rate'), { view: diffRegion, at: 0.2, hl: async () => [await box('td[data-k="new:13:2"]', 3), await union(['[data-testid="inspector"] .valbox.before', '[data-testid="inspector"] .valbox.after'], 6)] });
  await look('t10', { reuse: true, view: diffRegion, hl: async () => [await box('.sheet-tabs', 2)], at: 0.05 });
  await click('t11', await byText('[data-testid="change-item"]', 'Coastal Title'), { view: diffRegion, at: 0.25, hl: async () => [await box('.grid-wrap td.sel, .grid-wrap td.selected, td[data-k="new:5:6"]', 3), await box('.sheet-tab.active', 2)] });

  // ---------------------------------------------------------------- five kinds, on the reforecast (#10)
  await go(`/cr/${ids.reforecastCr}/changes`, 'elena');
  await look('k1b', { view: diffRegion, at: 0 });
  await click('k1b', await byText('[data-testid="change-item"]', 'Rent growth'), { view: diffRegion, at: 0.25 });
  await look('k1b', { reuse: true, view: async () => union(['[data-testid="inspector"]', 'td[data-k="new:18:2"]'], 16), hl: async () => [await box('td[data-k="new:18:2"]', 3), await union(['[data-testid="inspector"] .valbox.before', '[data-testid="inspector"] .valbox.after'], 6)], at: 0.55 });

  await click('k2b', await byText('[data-testid="change-item"]', 'Management fee'), { view: diffRegion, at: 0.08, hl: async () => [await box('td[data-k="new:11:2"]', 3)] });
  await look('k2b', { reuse: true, view: async () => box('[data-testid="inspector"]', 10), hl: async () => [await box('[data-testid="inspector"] .valbox.before .f', 2), await box('[data-testid="inspector"] .valbox.after .f', 2)], at: 0.3 });

  const recalcToggle = async () => byText('[data-testid="recalc-toggle"]', '40 recalculated');
  await click('k3b', await recalcToggle(), { view: diffRegion, at: 0.05 });
  await click('k3b', await byText('[data-testid="change-item"]', 'Net operating income'), { view: diffRegion, at: 0.45 });
  await look('k3b', { reuse: true, view: async () => union(['[data-testid="inspector"]', '.grid-wrap'], 0), hl: async () => [await box(await byText('[data-testid="inspector"] .small', 'formula is unchanged'), 5)], at: 0.7 });
  const hiToggle = async () => byText('label.toggle', 'Highlight recalculated');
  await click('k3c', await hiToggle(), { view: diffRegion, at: 0.15, hl: async () => [await box('.grid-wrap', 0)] });
  await click('k3c', await hiToggle(), { view: diffRegion, at: 0.55, hl: async () => [await box('.grid-wrap', 0)] });

  await click('k4b', await byText('[data-testid="change-list"] .chg', 'Row inserted'), { view: diffRegion, at: 0.15 });
  const rowOf = (text) => async () => box(await byText('.grid-wrap tr', text), 2);
  await look('k4b', { reuse: true, view: async () => union(['.grid-wrap tr:nth-child(1)', await byText('.grid-wrap tr', 'Total / weighted')], 30), hl: async () => [await rowOf('Tidewater')()], at: 0.4 });
  await click('k5b', await byText('[data-testid="change-list"] .chg', 'Row deleted'), { view: async () => union(['.grid-wrap tr:nth-child(1)', await byText('.grid-wrap tr', 'Total / weighted')], 30), at: 0.2, hl: async () => [await rowOf('Bayside')()] });
  await look('k6', { reuse: true, view: diffRegion, hl: async () => [await box('.legend', 6)], at: 0.1 });

  // ---------------------------------------------------------------- outputs, back on #4
  await go('/cr/4/changes', 'elena');
  await look('o1', { view: full(), hl: async () => [await box('.card.impact', 2)], at: 0.35 });
  const irrRow = async () => box(await byText('.card.impact tr', 'Levered IRR'), 0);
  await look('o2', { reuse: true, view: async () => box('.card.impact', 10), hl: async () => [await irrRow()], at: 0.05 });
  await look('o3', { reuse: true, view: async () => box('.card.impact', 10), hl: async () => [await union([await byText('.card.impact tr', 'Equity multiple'), await byText('.card.impact tr', 'debt service coverage')], 0)], at: 0.05 });
  await click('o4', '[data-testid="sheet-tab-Returns"]', { view: diffRegion, at: 0.45 });
  await click('o4', 'td[data-k="new:11:2"]', { view: diffRegion, at: 0.85 });
  await look('o5', { reuse: true, view: async () => union(['[data-testid="inspector"]', 'td[data-k="new:11:2"]'], 16), hl: async () => [await box('[data-testid="inspector"]', 0)], at: 0.05 });
  await look('o5', { reuse: true, view: diffRegion, hl: async () => [await union([await byText('[data-testid="change-item"]', 'Loan-to-value'), await byText('[data-testid="change-item"]', 'Coastal Title')], 4)], at: 0.5 });
  await look('o6', { reuse: true, view: async () => box('.card.impact', 10), hl: async () => [await box('[data-testid="impact-rule"]', 4)], at: 0.3 });

  // ---------------------------------------------------------------- review: conversation, checks, approval, conflicts, merge
  await click('r1', await byText('.tabs a.tab', 'Conversation'), { view: full(), at: 0.1 });
  await look('r1', { reuse: true, view: full(), hl: async () => [await box(await byText('.tl-item', 'Pacific Western quoted'), 2)], at: 0.35 });
  await look('r1', { reuse: true, view: full(), hl: async () => [await box(await byText('.sidebar-section', 'Reviewers'), 4)], at: 0.7 });
  await look('r2', { reuse: true, view: async () => box('[data-testid="checks-card"]', 60), hl: async () => [await box('[data-testid="checks-card"]', 3)], at: 0.1 });
  await look('r3', { reuse: true, view: async () => box('[data-testid="merge-box"]', 30), hl: async () => [await box('[data-testid="merge-box"]', 3)], at: 0.1 });
  // Sarah takes over through the person menu
  const topRight = { x: 860, y: 0, w: 580, h: 330 };
  await click('r4', '[data-testid="user-switcher"]', { view: topRight, at: 0.05 });
  await click('r4', '[data-testid="as-sarah"]', { view: topRight, at: 0.35, wait: 900 });
  await click('r4', '[data-testid="approve"]', { view: full(), at: 0.7, wait: 1200 });
  await click('r4', '[data-testid="submit-review"]', { view: full(), at: 1.0, wait: 900 });
  await look('r5', { view: async () => box('[data-testid="merge-box"]', 30), hl: async () => [await box('[data-testid="merge-box"]', 3)], at: 0.0 });
  await click('r5', '[data-testid="resolve-conflicts"]', { view: full(), at: 0.62, wait: 900 });
  const conflicts = async () => page.$$('[data-testid="conflict"]');
  await click('r6', await (await conflicts())[0].$('[data-testid="option-delete"]'), { view: async () => union(await conflicts(), 12), at: 0.3 });
  await click('r6', await (await conflicts())[1].$('[data-testid="custom-input"]'), { view: async () => box((await conflicts())[1], 12), at: 0.62 });
  await page.keyboard.down('Meta'); await page.keyboard.press('a'); await page.keyboard.up('Meta');
  await type('r6', '6.15%', { chunk: 1, at: 0.8, dur: 1.0, view: async () => box((await conflicts())[1], 12) });
  await page.waitForFunction(() => document.body.innerText.includes('2 of 2 decided'), { timeout: 15000 });
  await settle(800);
  await look('r7', { view: async () => box('[data-testid="merge-impact"]', 12), hl: async () => [await box('[data-testid="merge-impact"]', 2)], at: 0.05 });
  await click('r8', '[data-testid="complete-merge"]', { view: full(), at: 0.15, wait: 1500 });
  await page.waitForSelector('[data-testid="merge-verified"]', { timeout: 30000 });
  await settle(400);
  await look('r8', { view: async () => box('[data-testid="merge-verified"]', 60), hl: async () => [await box('[data-testid="merge-verified"]', 4)], at: 0.45 });

  // ---------------------------------------------------------------- a comment on a cell (#10, as Elena)
  await go(`/cr/${ids.reforecastCr}/changes`, 'elena');
  await look('c1', { view: diffRegion, at: 0 });
  await click('c1', '[data-testid="sheet-tab-Rent Roll"]', { view: diffRegion, at: 0.45 });
  await click('c1', 'td[data-k="new:8:6"]', { view: diffRegion, at: 0.75 });
  await click('c1', '[data-testid="inspector"] [data-testid="new-comment"]', { view: diffRegion, at: 0.95 });
  await type('c1', 'Is $46.50 net of the TI allowance, or before it?', { chunk: 4, at: 1.0, dur: 2.4, view: async () => union(['[data-testid="inspector"]', 'td[data-k="new:8:6"]'], 16) });
  await click('c2', '[data-testid="post-comment"]', { view: async () => union(['[data-testid="inspector"]', 'td[data-k="new:8:6"]'], 16), at: 0.05, wait: 700, hl: async () => [await box('[data-testid="thread"]', 4)] });
  await click('c2', await byText('.tabs a.tab', 'Conversation'), { view: full(), at: 0.6, wait: 700 });
  await look('c2', { reuse: true, view: async () => box('[data-testid="thread"]', 80), hl: async () => [await box('[data-testid="thread"]', 4)], at: 0.75 });

  // ---------------------------------------------------------------- the lease (#11, as David)
  await go(`/cr/${ids.leaseCr}`, 'david');
  await look('l1', { view: full(), at: 0.05, hl: async () => [await box('[data-testid="cr-title-h"]', 6)] });
  await look('l1', { reuse: true, view: full(), at: 0.6, hl: async () => [await box(await byText('.sidebar-section', 'Reviewers'), 4)] });
  await click('l2', '[data-testid="tab-changes"]', { view: full(), at: 0.1 });
  await look('l2', { reuse: true, view: full(), hl: async () => [await box('.diff-layout > .pane:last-child, .doc-layout > .pane:last-child, [data-testid="doc-change-item"]', 2)], at: 0.55 });
  const sel = async () => box('.blk.sel', 8);
  await click('l3', '[data-testid="doc-change-item"]', { view: full(), at: 0.08, wait: 700 });
  await look('l3', { reuse: true, view: async () => union(['.blk.sel', '[data-testid="doc-inspector"]'], 12), hl: async () => [await sel()], at: 0.3 });
  await click('l4', '[data-testid="blk-inserted"]', { view: async () => box('[data-testid="blk-inserted"]', 70), at: 0.1, hl: sel });
  await click('l5', '[data-testid="blk-deleted"]', { view: async () => box('[data-testid="blk-deleted"]', 70), at: 0.1, hl: sel });
  const insurance = async () => byText('[data-testid="blk-modified"]', 'umbrella');
  await click('l6', await insurance(), { view: async () => box(await insurance(), 70), at: 0.1, hl: sel });
  await click('l7', '[data-testid="mode-sbs"]', { view: full(), at: 0.1, wait: 600 });
  await click('l8', '[data-testid="mode-inline"]', { view: full(), at: 0.0, wait: 600 });
  await click('l8', '[data-testid="blk-inserted"]', { view: full(), at: 0.25, wait: 600 });
  await click('l8', '[data-testid="doc-inspector"] [data-testid="new-comment"]', { view: async () => union(['.blk.sel', '[data-testid="doc-inspector"]'], 12), at: 0.6 });
  await type('l8', 'One month is light for a dental build-out. Ask for two.', { chunk: 4, at: 0.75, dur: 2.4, view: async () => union(['.blk.sel', '[data-testid="doc-inspector"]'], 12) });
  await click('l8', '[data-testid="post-comment"]', { view: async () => union(['.blk.sel', '[data-testid="doc-inspector"]'], 12), at: 1.0, wait: 700, hl: async () => [await box('[data-testid="thread"]', 4)] });
  await click('l9', '[data-testid="approve"]', { view: full(), at: 0.1, wait: 1200 });
  await click('l9', '[data-testid="submit-review"]', { view: full(), at: 0.7, wait: 900 });
  await click('l10', await byText('.tabs a.tab', 'Conversation'), { view: full(), at: 0.0, wait: 700 });
  await page.waitForFunction(() => !document.querySelector('[data-testid="merge-button"]')?.disabled, { timeout: 15000 });
  await click('l10', '[data-testid="merge-button"]', { view: async () => box('[data-testid="merge-box"]', 30), at: 0.3, wait: 1500 });
  await page.waitForSelector('[data-testid="merge-verified"]', { timeout: 30000 });
  await settle(400);
  await look('l10', { view: async () => box('[data-testid="merge-verified"]', 60), hl: async () => [await box('[data-testid="merge-verified"]', 4)], at: 0.6 });
}

async function main() {
  rmSync(OUT, { recursive: true, force: true });
  mkdirSync(OUT, { recursive: true });
  const browser = await puppeteer.launch({ executablePath: CHROME, headless: true, defaultViewport: { ...VIEW, deviceScaleFactor: DSF } });
  page = await browser.newPage();
  page.setDefaultTimeout(20000);
  page.on('pageerror', (e) => console.error('PAGE ERROR', e.message));
  // toasts are fixed to the viewport, which a full-page screenshot cannot place; the screens show the result anyway
  await page.evaluateOnNewDocument(() => {
    document.addEventListener('DOMContentLoaded', () => {
      const s = document.createElement('style');
      s.textContent = '.toasts{display:none!important} *{caret-color:transparent}';
      document.head.appendChild(s);
    });
  });
  try {
    await shots();
  } finally {
    writeFileSync(path.join(OUT, 'manifest.json'), JSON.stringify({ view: VIEW, dsf: DSF, base: BASE, capturedAt: new Date().toISOString(), steps }, null, 1));
    await browser.close();
  }
  console.log(`captured ${steps.length} steps, ${n} screenshots in ${path.relative(process.cwd(), OUT)}`);
}

await main();
