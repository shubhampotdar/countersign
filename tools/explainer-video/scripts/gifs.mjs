/**
 * Records the short product GIFs for the repository's README from the private copy of the app, one
 * function per GIF, and encodes them with a two-pass palette. No captions or titles: app footage and a
 * drawn pointer only. Each GIF ends with a short cross-fade back to its first frame, so it loops cleanly.
 *
 * Writes the repository's docs/media/<name>.gif, and a contact sheet of four frames per GIF to work/gif-review/.
 *
 *   node scripts/gifs.mjs [name ...]   (needs the copy running and prepared: app.mjs start, prepare.mjs --readme)
 *
 * Some GIFs approve, merge or upload, so record them on a freshly seeded copy (npm run gifs does this).
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, statSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { parseArgs } from 'node:util';
import {
  APP_DIR,
  BASE,
  CHROME,
  FFMPEG,
  WORK,
  loadPuppeteer,
  readJson,
  requireTools,
} from './lib/config.mjs';
import { APP } from './app.mjs';
import { approve } from './lib/api.mjs';
import { FPS, VIEWPORT, createFrames, preparePage } from './lib/frames.mjs';
import { LOCALE } from './lib/steady.mjs';

const MEDIA = path.join(APP_DIR, 'docs/media');
const FRAMES = path.join(WORK, 'gif-frames');
const REVIEW = path.join(WORK, 'gif-review');
const PAGE_TIMEOUT_MS = 20_000;
const SLOW_TIMEOUT_MS = 30_000; // merges recalculate and rewrite whole workbooks
/** A lease that went out stamped and came back edited, from the copy's examples/ (see app.mjs seed). */
const RETURNED_COPY = path.join(APP, 'examples', 'Office Lease - tenant comments.docx');
const LOOP_FADE_FRAMES = 4; // cross-fade from the last frame back to the first
const DITHER = 'dither=bayer:bayer_scale=4:diff_mode=rectangle'; // a light ordered dither
const SIZE_WARNING = 4 * 1024 * 1024;
const SHEET_FRAMES = 4;
const SHEET_WIDTH = 600; // of each frame on a contact sheet

const ids = readJson(path.join(WORK, 'prepared.json'));
let f; // the frame recorder of the GIF being made

const chip = (kind) => `[data-testid="kind-filter"] [data-kind="${kind}"]`;
/** The first element matching `selector` whose text contains `text`. */
async function withText(selector, text) {
  for (const h of await f.page.$$(selector)) {
    if ((await h.evaluate((e) => e.innerText)).includes(text)) return h;
  }
  throw new Error(`no ${selector} containing "${text}"`);
}
const changeItem = (text) => withText('[data-testid="change-item"]', text);
const docItem = (text) => withText('[data-testid="doc-change-item"]', text);

/** The hero: filter a workbook change request to formula changes and step through them. */
async function diffTour() {
  await f.go(`/cr/${ids.everyKind}/changes`, 'elena');
  await f.scroll('[data-testid="kind-filter"]', { seconds: 0 });
  await f.place({ x: 700, y: 430 });
  await f.hold(1.4);
  await f.click(chip('formula'), { hold: 0.8 });
  await f.click(await changeItem('Going-in cap rate'), { hold: 2.2 });
  await f.click(await changeItem('Management fee'), { hold: 2.8 });
  await f.click(chip('formula'), { hold: 0.4 }); // the filter off again, as at the start
  await f.returnHome();
}

/** A key output that moved, the edits that drove it, and a jump to one of them. */
async function traceOutput() {
  await f.go(`/cr/${ids.everyKind}`, 'elena');
  await f.scroll('.card.impact', { seconds: 0 });
  const irrDrivers = '[data-testid="output-drivers"]'; // the first output is levered IRR
  await f.place({ x: 640, y: 200 });
  await f.hold(1.4);
  await f.click(`${irrDrivers} [data-testid="output-drivers-more"]`, { hold: 1.6 });
  // the inserted tenant row; its link opens the Changes tab at the top of the page
  await f.click(`${irrDrivers} [data-testid="output-driver"][data-kind="rowsInserted"]`, {
    hold: 0.5,
  });
  await f.scroll('[data-testid="kind-filter"]', { seconds: 0.9 });
  await f.move('.grid-wrap td.sel', { at: { x: 0.85, y: 0.6 } });
  await f.hold(3);
}

/** Inserted and deleted rows lined up, and a formula that only moved down a row, not flagged. */
async function structure() {
  await f.go(`/cr/${ids.everyKind}/changes?sheet=Rent%20Roll&r=14&c=1`, 'elena');
  await f.scroll('[data-testid="kind-filter"]', { seconds: 0 });
  await f.scroll('td[data-k="new:18:1"]', { within: '.grid-wrap', axis: 'y', seconds: 0 });
  await f.place({ x: 560, y: 470 });
  await f.hold(1.6);
  await f.click('td[data-k="old:22:1"]', { hold: 1.8 }); // the deleted row, where it was
  // J16, the rent of the row below the inserted one: its formula now reads row 16, not 15
  const rent = 'td[data-k="new:16:10"]';
  await f.move({ x: 700, y: 560 }, { seconds: 0.4 });
  await f.scroll(rent, { within: '.grid-wrap', axis: 'x', seconds: 0.8 });
  await f.click(rent, { hold: 3 });
  await f.scroll('td[data-k="new:14:1"]', { within: '.grid-wrap', axis: 'x', seconds: 0.6 });
  await f.click('td[data-k="new:14:1"]', { hold: 0.4 });
  await f.returnHome();
}

/** A Word change request: the inline redline, then a paragraph moved to another section. */
async function wordRedline() {
  await f.go(`/cr/${ids.purchaseAgreement}/changes`, 'elena');
  await f.scroll('[data-testid="mode-inline"]', { seconds: 0, gap: 80 });
  const allChanges = () => withText('button', 'All changes');
  // first frame: the document at the first change, with the list of changes beside it
  await (await docItem('Wording changed')).click();
  await f.settle(800);
  await (await allChanges()).click();
  await f.settle();
  await f.place({ x: 600, y: 300 });
  await f.hold(1.4);
  await f.click(await docItem('Wording changed'), { wait: 800, hold: 2.2 });
  await f.click(await allChanges(), { hold: 0.3 });
  await f.click(await docItem('Paragraph moved'), { wait: 800, hold: 0.6 });
  await f.move('[data-testid="moved-here"]', { at: { x: 0.9, y: 0.7 } });
  await f.hold(2.6);
}

/** Decide two conflicts, merge, and the app's read-back check of the written file. */
async function mergeConflict() {
  await approve(ids.refinance, ['sarah', 'elena']);
  await f.go(`/cr/${ids.refinance}/merge`, 'elena');
  await f.page.waitForSelector('[data-testid="conflict"]', { timeout: SLOW_TIMEOUT_MS });
  await f.scroll('[data-testid="conflict"]', { seconds: 0 });
  await f.place({ x: 640, y: 160 });
  await f.hold(1.4);
  const conflicts = await f.page.$$('[data-testid="conflict"]');
  await f.click(await conflicts[0].$('[data-testid="option-delete"]'), { hold: 0.6 });
  await f.click(await conflicts[1].$('[data-testid="custom-input"]'));
  await f.type('6.15%', { wait: 600 });
  await f.page.waitForFunction(() => document.body.innerText.includes('2 of 2 decided'));
  await f.hold(1);
  await f.click('[data-testid="complete-merge"]', {
    wait: 1500,
    after: () =>
      f.page.waitForSelector('[data-testid="merge-verified"]', { timeout: SLOW_TIMEOUT_MS }),
  });
  await f.scroll('[data-testid="merge-verified"]', { seconds: 0.6, gap: 80 });
  await f.move('[data-testid="merge-verified"]', { at: { x: 0.75, y: 0.5 } });
  await f.hold(2.8);
}

/** A copy that came back by email, recognised by the stamp it was downloaded with. */
async function returnedCopy() {
  await f.go(`/f/${ids.leaseFile}`, 'elena');
  await f.place({ x: 700, y: 300 });
  await f.hold(1.2);
  await f.click('[data-testid="place-copy"]', { hold: 0.6 });
  // aimed only once the dialog has finished sliding in, or the click can land beside the drop area
  await f.page.waitForSelector('.modal .dropzone', { visible: true });
  await f.settle(600);
  await f.click('.modal .dropzone', {
    file: RETURNED_COPY,
    wait: 1200,
    after: () =>
      f.page.waitForSelector('[data-testid="place-result"]', { timeout: SLOW_TIMEOUT_MS }),
    hold: 0.4,
  });
  await f.move('[data-testid="place-result"]', { at: { x: 0.8, y: 0.12 } }); // the stamp it found
  await f.hold(2.6);
  await f.click('[data-testid="place-open"]', { wait: 1500, hold: 2.6 });
}

/**
 * Find in this sheet: the words looked for, found on both versions, in values and formulas, and
 * stepped through. "health" finds tenants on both versions and the deleted row on the earlier one.
 */
const FIND_WORD = 'health';
async function findInSheet() {
  await f.go(`/cr/${ids.everyKind}/changes?sheet=Rent%20Roll&r=1&c=1`, 'elena');
  await f.scroll('[data-testid="kind-filter"]', { seconds: 0 });
  await f.place({ x: 760, y: 430 });
  await f.hold(1.2);
  await f.click('button[aria-label="Find in this sheet"]', { hold: 0.3 });
  await f.type(FIND_WORD, { wait: 600 });
  const found = await f.page.$eval('[data-testid="find-count"]', (e) => e.textContent ?? '');
  if (!/ of ([2-9]|\d\d)/.test(found))
    throw new Error(`"${FIND_WORD}" should match at least two cells; the bar says "${found}"`);
  await f.hold(1.4);
  await f.click('button[aria-label="Next match"]', { hold: 1.6 });
  await f.click('button[aria-label="Next match"]', { hold: 2.2 });
  await f.returnHome();
}

/**
 * A document merge where Main and the draft changed different sentences of the same paragraphs:
 * combined, listed before merging, and one shown where it is in the merged file. Each side also
 * changed a paragraph of its own, and both the renewal notice period: that conflict is decided first.
 */
async function combinedParagraphs() {
  if (!ids.leaseCombined) throw new Error('run prepare.mjs --readme first: no combined example');
  await approve(ids.leaseCombined, ['elena']);
  await f.go(`/cr/${ids.leaseCombined}/merge`, 'elena');
  const list = '[data-testid="combined-paragraphs"]';
  await f.page.waitForSelector(list, { timeout: SLOW_TIMEOUT_MS });
  await f.scroll(list, { seconds: 0, gap: 80 });
  await f.place({ x: 700, y: 260 });
  await f.hold(1.8);
  // the renewal period: the tenant's six months, the draft's side
  const conflict = '[data-testid="conflict"]';
  await f.scroll(conflict, { seconds: 0.6, gap: 80 });
  await f.click(`${conflict} [data-testid="choose-branch"]`, { hold: 0.4 });
  await f.page.waitForFunction(() => document.body.innerText.includes('1 of 1 decided'));
  await f.hold(1.2);
  await f.scroll(list, { seconds: 0.6, gap: 80 });
  await f.click(`${list} li:first-child button`, {
    wait: 1200,
    after: () => f.page.waitForSelector('.blk.combined.sel', { timeout: SLOW_TIMEOUT_MS }),
  });
  await f.move('.blk.combined.sel', { at: { x: 0.85, y: 0.5 } });
  await f.hold(3);
}

const GIFS = {
  'diff-tour': diffTour,
  'trace-output': traceOutput,
  structure,
  'word-redline': wordRedline,
  'merge-conflict': mergeConflict,
  'returned-copy': returnedCopy,
  'find-in-sheet': findInSheet,
  'combined-paragraphs': combinedParagraphs,
};

// ------------------------------------------------------------------ encoding
function ffmpeg(args) {
  const r = spawnSync(FFMPEG, ['-hide_banner', '-loglevel', 'error', '-y', ...args], {
    stdio: 'inherit',
  });
  if (r.status !== 0) throw new Error(`ffmpeg failed (${r.status ?? r.error})`);
}

/** Frames that fade from the last frame back to the first. */
function loopFade(frames, dir) {
  const first = frames[0].file;
  const last = frames.at(-1).file;
  for (let i = 1; i <= LOOP_FADE_FRAMES; i++) {
    const file = path.join(dir, `fade${i}.png`);
    const opacity = (i / (LOOP_FADE_FRAMES + 1)).toFixed(3);
    ffmpeg([
      '-i',
      first,
      '-i',
      last,
      '-filter_complex',
      `[0][1]blend=all_opacity=${opacity}`,
      file,
    ]);
    frames.push({ file, dur: 1 / FPS });
  }
}

function encode(name, frames, dir) {
  const list = path.join(dir, 'frames.ffconcat');
  const quote = (p) => `'${p.replaceAll("'", "'\\''")}'`;
  const lines = ['ffconcat version 1.0'];
  for (const fr of frames) lines.push(`file ${quote(fr.file)}`, `duration ${fr.dur.toFixed(4)}`);
  lines.push(`file ${quote(frames.at(-1).file)}`); // the demuxer ignores the last duration otherwise
  writeFileSync(list, `${lines.join('\n')}\n`);
  const input = ['-f', 'concat', '-safe', '0', '-i', list];
  const palette = path.join(dir, 'palette.png');
  ffmpeg([...input, '-vf', `fps=${FPS},palettegen=stats_mode=diff`, palette]);
  const out = path.join(MEDIA, `${name}.gif`);
  ffmpeg([
    ...input,
    '-i',
    palette,
    '-lavfi',
    `fps=${FPS}[v];[v][1:v]paletteuse=${DITHER}`,
    '-loop',
    '0',
    out,
  ]);
  return out;
}

/** Four evenly spaced frames side by side, for review. */
function contactSheet(name, gif, seconds) {
  const times = Array.from(
    { length: SHEET_FRAMES },
    (_, i) => (seconds * (i + 0.5)) / SHEET_FRAMES,
  );
  const select = times
    .map((t) => `lt(prev_t\\,${t.toFixed(3)})*gte(t\\,${t.toFixed(3)})`)
    .join('+');
  ffmpeg([
    '-i',
    gif,
    '-vf',
    `select='${select}',scale=${SHEET_WIDTH}:-1:flags=lanczos,tile=${SHEET_FRAMES}x1:padding=6:color=white`,
    '-frames:v',
    '1',
    '-q:v',
    '3',
    path.join(REVIEW, `${name}.jpg`),
  ]);
}

async function record(browser, name) {
  const dir = path.join(FRAMES, name);
  const page = await browser.newPage();
  page.setDefaultTimeout(PAGE_TIMEOUT_MS);
  page.on('pageerror', (e) => console.error(`${name}: page error:`, e.message));
  await preparePage(page);
  f = createFrames(page, { outDir: dir, base: BASE });
  await GIFS[name]();
  await page.close();
  if (f.unsteady.size) console.warn(`${name}: a time not steadied: ${[...f.unsteady].join(' | ')}`);
  const frames = f.frames;
  loopFade(frames, dir);
  const seconds = frames.reduce((s, fr) => s + fr.dur, 0);
  const gif = encode(name, frames, dir);
  contactSheet(name, gif, seconds);
  const bytes = statSync(gif).size;
  const mb = (bytes / 1024 / 1024).toFixed(2);
  console.log(
    `${name}.gif: ${VIEWPORT.width}x${VIEWPORT.height}, ${seconds.toFixed(1)} s at ${FPS} fps, ${mb} MB` +
      (bytes > SIZE_WARNING ? '  (over 4 MB)' : ''),
  );
}

async function main() {
  const { positionals, values } = parseArgs({
    allowPositionals: true,
    options: { help: { type: 'boolean', short: 'h' } },
  });
  if (values.help) {
    console.log(`usage: node scripts/gifs.mjs [${Object.keys(GIFS).join(' | ')} ...]`);
    return;
  }
  const names = positionals.length ? positionals : Object.keys(GIFS);
  const unknown = names.filter((n) => !GIFS[n]);
  if (unknown.length) throw new Error(`unknown GIF: ${unknown.join(', ')}`);
  requireTools(['chrome', 'puppeteer', 'ffmpeg']);
  mkdirSync(MEDIA, { recursive: true });
  mkdirSync(REVIEW, { recursive: true });
  const browser = await loadPuppeteer().launch({
    executablePath: CHROME,
    headless: true,
    defaultViewport: { ...VIEWPORT, deviceScaleFactor: 1 },
    args: [`--lang=${LOCALE}`],
  });
  try {
    for (const name of names) await record(browser, name);
  } finally {
    await browser.close();
  }
}

await main();
