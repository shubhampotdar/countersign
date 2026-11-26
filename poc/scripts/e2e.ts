/**
 * End-to-end run in a real browser (your installed Google Chrome, driven by
 * puppeteer-core). Seeds a separate copy of the demo data, starts the app on
 * port 4310, clicks through the whole workflow, saves screenshots to
 * docs/screenshots/, and checks the merged files by re-opening them.
 *
 *   npm run e2e
 */
import { spawn, spawnSync, type ChildProcess } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, openSync, readdirSync, rmSync, unlinkSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import puppeteer, { type ElementHandle } from 'puppeteer-core';
import { parseXlsx } from '../src/engine/xlsx/parse';
import { parseDocx } from '../src/engine/docx/parse';
import { cellKey } from '../src/engine/xlsx/types';
import { readStamp } from '../src/engine/stamp';

const PORT = 4310;
const BASE = `http://localhost:${PORT}`;
const DATA = path.join(os.tmpdir(), 'countersign-e2e');
const SHOTS = path.resolve('docs/screenshots');
const DEMO = path.resolve('demo-files');
const CHROME = process.env.CHROME_PATH ?? [
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome', '/usr/bin/chromium',
].find((p) => existsSync(p));
if (!CHROME) throw new Error('Google Chrome not found; set CHROME_PATH.');

const env = { ...process.env, PORT: String(PORT), COUNTERSIGN_DATA: DATA, NODE_OPTIONS: '--disable-warning=ExperimentalWarning' };
let server: ChildProcess | null = null;
let shuttingDown = false;
const results: string[] = [];
const ok = (msg: string) => { results.push(`✔ ${msg}`); console.log(`  ✔ ${msg}`); };
function assert(cond: unknown, msg: string): asserts cond {
  if (!cond) throw new Error(`Assertion failed: ${msg}`);
  ok(msg);
}
const sha256 = (b: Buffer) => createHash('sha256').update(b).digest('hex');

async function api(p: string, user = 'elena', init: RequestInit = {}) {
  const r = await fetch(`${BASE}/api${p}`, { ...init, headers: { 'x-user-id': user, ...(init.headers ?? {}) } });
  if (!r.ok) throw new Error(`${p}: ${r.status} ${await r.text()}`);
  return r;
}
const json = async (p: string, user = 'elena') => (await api(p, user)).json();
const post = async (p: string, body: unknown, user = 'elena') =>
  (await api(p, user, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) })).json();
const raw = async (versionId: number) => Buffer.from(await (await api(`/versions/${versionId}/download?raw=1`)).arrayBuffer());
const hasChart = async (buf: Buffer) => Object.keys((await JSZip.loadAsync(buf)).files).includes('xl/charts/chart1.xml');

async function main() {
  rmSync(DATA, { recursive: true, force: true });
  mkdirSync(DATA, { recursive: true });
  mkdirSync(SHOTS, { recursive: true });
  for (const f of readdirSync(SHOTS)) if (f.endsWith('.png')) unlinkSync(path.join(SHOTS, f));
  console.log('Seeding a fresh copy of the demo data…');
  const seed = spawnSync('npx', ['tsx', 'scripts/seed.ts', '--force'], { stdio: 'inherit', env });
  if (seed.status !== 0) throw new Error('seed failed');
  if (!existsSync('dist/web/index.html')) spawnSync('npx', ['vite', 'build', '--logLevel', 'warn'], { stdio: 'inherit', env });
  const log = openSync(path.join(DATA, 'server.log'), 'a');
  server = spawn('npx', ['tsx', 'src/server/index.ts'], { env, stdio: ['ignore', log, log] });
  server.on('exit', (code, sig) => { if (!shuttingDown) console.error(`\nSERVER EXITED (code ${code}, signal ${sig}); see ${path.join(DATA, 'server.log')}`); });
  for (let i = 0; i < 60; i++) {
    try { await fetch(`${BASE}/api/bootstrap`); break; } catch { await new Promise((r) => setTimeout(r, 500)); }
  }
  const browser = await puppeteer.launch({ executablePath: CHROME, headless: true, defaultViewport: { width: 1440, height: 900, deviceScaleFactor: 1.5 } });
  const page = await browser.newPage();
  page.setDefaultTimeout(30000);
  page.setDefaultNavigationTimeout(30000);
  page.on('pageerror', (e) => { console.error('PAGE ERROR', e); results.push(`✘ page error: ${e}`); });
  page.on('console', (m) => { if (m.type() === 'error') console.error('console error:', m.text()); });
  await page.evaluateOnNewDocument(() => { if (!localStorage.getItem('countersign.user')) localStorage.setItem('countersign.user', 'marcus'); });

  const shot = async (name: string, fullPage = false) => {
    // full-page captures start from the top so the sticky header is not caught mid-page
    if (fullPage) await page.evaluate(() => window.scrollTo(0, 0));
    await new Promise((r) => setTimeout(r, 350));
    await page.screenshot({ path: path.join(SHOTS, `${name}.png`), fullPage });
    console.log(`    screenshot ${name}.png`);
  };
  const click = async (testId: string) => {
    const el = await page.waitForSelector(`[data-testid="${testId}"]`, { visible: true, timeout: 15000 });
    await el!.click();
  };
  const type = async (testId: string, text: string) => {
    const el = await page.waitForSelector(`[data-testid="${testId}"]`, { visible: true });
    await el!.click();
    await el!.evaluate((e) => (e as HTMLInputElement).select?.());
    await el!.type(text);
  };
  const waitText = (text: string, timeout = 20000) =>
    page.waitForFunction((t) => document.body.innerText.includes(t), { timeout }, text);
  const go = async (p: string) => { await page.goto(`${BASE}${p}`, { waitUntil: 'networkidle0' }); };
  const clickText = async (selector: string, text: string) => {
    await page.waitForFunction((s, t) => [...document.querySelectorAll(s)].some((e) => (e as HTMLElement).innerText.includes(t)), {}, selector, text);
    await page.evaluate((s, t) => { const e = [...document.querySelectorAll(s)].find((x) => (x as HTMLElement).innerText.includes(t)) as HTMLElement; e.click(); }, selector, text);
  };
  const switchUser = async (id: string) => {
    // The switcher is a toggle, so a click that lands while the menu is already open closes it.
    // Retry until the menu item is actually visible instead of assuming one click opens it.
    let switched = false;
    for (let attempt = 0; attempt < 4 && !switched; attempt++) {
      await click('user-switcher');
      const item = await page
        .waitForSelector(`[data-testid="as-${id}"]`, { visible: true, timeout: 3000 })
        .catch(() => null);
      if (item) {
        await item.click();
        switched = true;
      }
    }
    if (!switched) throw new Error(`Could not open the person menu to act as ${id}`);
    await new Promise((r) => setTimeout(r, 600));
  };
  const approveAs = async (user: string, crId: number) => {
    await switchUser(user);
    await go(`/cr/${crId}`);
    await click('approve');
    await click('submit-review');
    await waitText('Approved');
  };
  const mergeEnabled = () => page.waitForFunction(() => !(document.querySelector('[data-testid="merge-button"]') as HTMLButtonElement)?.disabled);
  const upload = async (testId: string, file: string) => {
    const input = await page.waitForSelector(`[data-testid="${testId}"]`) as ElementHandle<HTMLInputElement>;
    await input.uploadFile(file);
  };

  // ------------------------------------------------------------ 1. clean path on the workbook, key outputs, sign-off rule, verified merge
  console.log('\nClean path: draft → upload → change request → outputs → diff → comment → approve (incl. impact rule) → verified merge');
  await go('/');
  await waitText('120 Harbor Way Acquisition');
  await shot('01-home');
  await click('workspace-card');
  await waitText('Harbor Way Acquisition Model.xlsx');
  await shot('02-workspace-files');
  await click('tab-requests');
  await waitText('Refinance case');
  await shot('03-workspace-change-requests');
  await go('/w/1');
  await clickText('[data-testid="file-row"]', 'Acquisition Model');
  await page.waitForSelector('[data-testid="preview-grid"]');
  await page.waitForSelector('[data-testid="locked-versions"]');
  await page.click('td[data-k="new:13:2"]');
  await page.waitForSelector('[data-testid="blame"]');
  await waitText('Lender term sheet');
  await shot('04-file-main-locked-version-last-changed-by');
  ok('“Last changed by” shows the change request that set the interest rate; the locked “IC version” is listed');

  await click('start-draft');
  await type('draft-name', '2027 opex budget');
  await click('create-draft');
  await page.waitForFunction(() => location.pathname.startsWith('/d/'));
  await waitText('No changes yet');
  const draftId = Number(page.url().split('/d/')[1]);
  const edited = Buffer.from(await (await api(`/drafts/${draftId}/sample-edit`, 'marcus')).arrayBuffer());
  const editedPath = path.join(DATA, 'Harbor Way Model - edited.xlsx');
  writeFileSync(editedPath, edited);
  assert((await readStamp(edited))?.label.startsWith('Main version 4'), 'the downloaded copy carries a version stamp (Main version 4)');
  await upload('upload-input', editedPath);
  await type('upload-message', 'Opex to the 2027 budget; reserves now grow with inflation');
  await click('upload-submit');
  await waitText('cells changed');
  await page.waitForSelector('[data-testid="impact-panel"]');
  const summary = await page.$eval('[data-testid="draft-summary"]', (e) => (e as HTMLElement).innerText);
  assert(/1 input, 5 formulas/.test(summary), `draft summary after upload: “${summary}”`);
  await shot('05-draft-after-upload-with-outputs');

  await click('ask-review');
  await type('cr-title', 'Opex to 2027 budget ($11.40/SF) and inflation-linked reserves');
  await type('cr-description', 'Property manager’s 2027 budget came in at $11.40/SF. Capital reserves now grow with expense inflation instead of staying flat.');
  await click('open-cr');
  await page.waitForFunction(() => location.pathname.startsWith('/cr/'));
  await page.waitForSelector('[data-testid="summary-card"]');
  await waitText('all passing');
  const crId = Number(page.url().split('/cr/')[1]);
  const cr10 = await json(`/change-requests/${crId}`);
  assert(cr10.impact?.rows?.length === 5 && cr10.impact.rows[0].label === 'Levered IRR', `outputs panel: IRR ${cr10.impact.rows[0].before.text} → ${cr10.impact.rows[0].after.text} (${cr10.impact.rows[0].deltaText})`);
  await shot('06-change-request-outputs-and-checks', true);

  await click('tab-changes');
  await page.waitForSelector('[data-testid="diff-grid"]');
  await shot('07-diff-overview');
  await clickText('[data-testid="change-item"]', 'Operating expenses');
  await page.waitForSelector('[data-testid="inspector"]');
  await type('new-comment', 'Is this the budget the property manager sent on 20 Nov, or the draft from October?');
  await click('post-comment');
  await page.waitForSelector('[data-testid="thread"]');
  await shot('08-diff-cell-comment');
  await clickText('[data-testid="change-item"]', 'Capital reserves');
  await waitText('BEFORE');
  await shot('09-diff-formula-change');
  await clickText('[data-testid="recalc-toggle"]', 'recalculated');
  await shot('10-diff-recalculated');

  assert((await page.$('[data-testid="approve"]')) === null, 'the author does not get an Approve button on their own request');
  const selfApprove = await fetch(`${BASE}/api/change-requests/${crId}/reviews`, { method: 'POST', headers: { 'x-user-id': 'marcus', 'content-type': 'application/json' }, body: JSON.stringify({ state: 'approved' }) });
  assert(selfApprove.status === 403, 'the server refuses self-approval (403)');

  await approveAs('elena', crId);
  const after1 = await json(`/change-requests/${crId}`);
  if (after1.rule?.triggered?.length) {
    await page.waitForSelector('[data-testid="rule-row"]');
    await approveAs('sarah', crId);
  }
  await mergeEnabled();
  await shot('11-approved-ready-to-merge', true);
  await click('merge-button');
  await waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');
  await shot('12-merged-and-verified', true);
  const file = await json('/files/1');
  assert(file.versions[0].cr?.id === crId, `Main version ${file.versions[0].number} links back to change request #${file.versions[0].cr.number}`);
  assert(file.versions[0].write_mode === 'copy', 'Main had not moved, so the reviewed draft bytes became Main unchanged');
  await go('/f/1');
  await click('tab-history');
  await page.waitForSelector('[data-testid="version-row"]');
  await shot('13-file-version-history');

  // ------------------------------------------------------------ 2. structural three-way merge, patched losslessly
  console.log('\nThree-way merge with an inserted row (#3 Brightline Dental): impact rule, lossless writer, self-check');
  await switchUser('elena');
  await go('/cr/3');
  await waitText('No conflicts with Main');
  await page.waitForSelector('[data-testid="rule-row"]');
  await shot('14-impact-rule-needs-partner', true);
  const cr3 = await json('/change-requests/3');
  assert(cr3.interactions?.sharedOutputs?.includes('Levered IRR'), `interaction warning (non-blocking): both sides’ changes feed ${cr3.interactions?.sharedOutputs?.join(', ')}`);
  await page.waitForSelector('[data-testid="interactions"]');
  assert(cr3.rule.triggered.some((t: any) => t.label === 'Levered IRR'), `rule triggered: ${cr3.rule.triggered.map((t: any) => `${t.label} ${t.deltaText}`).join(', ')} > ${cr3.rule.bps} bps needs ${cr3.rule.approverName}`);
  await click('approve');
  await click('submit-review');
  await waitText('Approved');
  const refused = await fetch(`${BASE}/api/change-requests/3/merge`, { method: 'POST', headers: { 'x-user-id': 'elena', 'content-type': 'application/json' }, body: '{}' });
  assert(refused.status === 409 && /Sarah Whitfield/.test(await refused.text()), 'the server refuses the merge until the named approver signs off');
  await approveAs('sarah', 3);
  await mergeEnabled();
  await click('merge-button');
  await waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');
  {
    const f = await json('/files/1');
    const buf = await raw(f.main.id);
    const m = await parseXlsx(buf);
    const rr = m.sheets.find((s) => s.name === 'Rent Roll')!;
    const names = Object.values(rr.cells).filter((c) => c.c === 1 && c.r >= 4 && c.r <= 10).sort((a, b) => a.r - b.r).map((c) => c.value);
    assert(names.includes('Brightline Dental Group') && !names.includes('Coastal Title Co.'), `merged rent roll keeps Main’s deletion and the draft’s insertion: ${names.join(', ')}`);
    const total = Object.values(rr.cells).find((c) => c.value === 'Total / weighted average')!;
    assert(rr.cells[cellKey(total.r, 7)].formula === `SUM(G4:G${total.r - 1})`, `total formula covers every tenant: =${rr.cells[cellKey(total.r, 7)].formula}`);
    assert(f.versions[0].write_mode === 'patch', 'written by patching Main’s package (rows shifted in place), not rebuilt');
    assert(await hasChart(buf), 'the chart in the model survived the structural merge');
    const zip = await JSZip.loadAsync(buf);
    const cfSheet = await zip.file('xl/worksheets/sheet3.xml')!.async('string');
    assert(/conditionalFormatting sqref="B20:F20"/.test(cfSheet), 'the conditional format on debt service coverage survived');
    const rec = (await json('/change-requests/3')).mergeRecord;
    assert(rec.self_check.ok && rec.self_check.confirmed.fromDraft > 0 && rec.self_check.confirmed.fromMain > 0, `merge verified: ${rec.self_check.confirmed.fromDraft} draft changes and ${rec.self_check.confirmed.fromMain} Main changes confirmed in the written file`);
  }

  // ------------------------------------------------------------ 3. conflict path with live outputs, then the evidence pack
  console.log('\nConflict path (#4 Refinance case): live outputs on the resolution screen, decisions, evidence pack');
  await approveAs('sarah', 4);
  await switchUser('priya');
  await go('/cr/4');
  await waitText('conflicts with Main need a decision');
  await shot('15-change-request-with-conflicts', true);
  await click('resolve-conflicts');
  await page.waitForSelector('[data-testid="conflict"]');
  const conflicts = await page.$$('[data-testid="conflict"]');
  assert(conflicts.length === 2, '2 conflicts: Coastal Title row deleted vs edited, interest rate changed on both sides');
  await conflicts[0].$eval('[data-testid="option-delete"]', (b) => (b as HTMLElement).click());
  await waitText('1 of 2 decided');
  await conflicts[1].$eval('[data-testid="custom-input"]', (el) => { (el as HTMLInputElement).scrollIntoView({ block: 'center' }); (el as HTMLInputElement).focus(); });
  await page.keyboard.type('6.15%');
  await waitText('2 of 2 decided');
  await waitText('Outputs after merging with these decisions');
  const pv0 = await post('/change-requests/4/merge-preview', {}, 'priya');
  const decisions = Object.fromEntries(pv0.conflicts.map((c: any) => [c.id, c.kind === 'cell' ? 'custom:6.15%' : 'delete']));
  const pv = await post('/change-requests/4/merge-preview', { resolutions: decisions }, 'priya');
  assert(pv.impact?.mode === 'merge' && pv.impact.rows.length === 5, `resolution screen shows outputs for the chosen decisions: IRR ${pv.impact.rows[0].before.text} → ${pv.impact.rows[0].after.text}`);
  await shot('16-conflicts-decided-with-live-outputs', true);
  await click('complete-merge');
  await waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');
  await shot('17-conflicts-merged-and-verified', true);
  let mergedMainId = 0;
  {
    const f = await json('/files/1');
    mergedMainId = f.main.id;
    const buf = await raw(f.main.id);
    const m = await parseXlsx(buf);
    const a = m.sheets.find((s) => s.name === 'Assumptions')!;
    assert(Math.abs((a.cells[cellKey(13, 2)].value as number) - 0.0615) < 1e-12, 'interest rate is the typed decision, 6.15%');
    assert(a.cells[cellKey(11, 2)].value === 0.65 && a.cells[cellKey(26, 2)].value === 0.06, 'non-conflicting LTV (65%) and exit cap (6.00%) merged automatically');
    const ret = m.sheets.find((s) => s.name === 'Returns')!;
    const irr = Object.values(ret.cells).find((c) => c.formula?.startsWith('IRR('))!;
    assert(typeof irr.value === 'number' && irr.value > 0.05 && irr.value < 0.3, `IRR recalculated after merge: ${(irr.value as number * 100).toFixed(1)}%`);
    assert(f.versions[0].write_mode === 'patch' && await hasChart(buf), 'cell-only merge patched Main’s file; chart intact');
  }
  await click('evidence-button');
  await page.waitForSelector('[data-testid="evidence"]');
  await page.waitForSelector('[data-testid="evidence-conflicts"]');
  await shot('18-evidence-pack', true);
  {
    const ev = await json('/change-requests/4/evidence');
    const mergedBytes = await raw(mergedMainId);
    assert(ev.fileHashes.mergedMain.sha256 === sha256(mergedBytes), 'evidence: SHA-256 of the merged Main matches the downloaded bytes');
    const sarah = ev.reviews.find((r: any) => r.reviewer.id === 'sarah');
    assert(sarah && sarah.sha256 === ev.fileHashes.finalDraftVersion.sha256 && sarah.matchesFinalDraft, 'evidence: the partner’s approval is bound to the SHA-256 of the exact draft version approved');
    assert(ev.conflicts.length === 2 && ev.conflicts.some((c: any) => c.decision === 'custom:6.15%' && c.decidedBy.id === 'priya'), 'evidence: each conflict with its decision and who took it');
    assert(ev.merge.selfCheck.ok && ev.checks.length >= 3 && ev.keyOutputImpact?.outputs?.length === 5, 'evidence: self-check result, checks and key-output impact are included');
    assert(ev.whatChanged.cells.some((c: any) => c.cell === 'B13' && c.after.value === '6.25%'), 'evidence: input changes listed with before and after');
    const dl = await api('/change-requests/4/evidence?download=1');
    assert(/attachment/.test(dl.headers.get('content-disposition') ?? ''), 'evidence downloads as a JSON file');
  }

  // ------------------------------------------------------------ 4. documents
  console.log('\nDocuments: redline, clean three-way merge (#6) and conflicts (#5)');
  await switchUser('david');
  await go('/cr/6/changes');
  await page.waitForSelector('[data-testid="doc-page"]');
  await clickText('[data-testid="doc-change-item"]', 'Wording changed');
  await page.waitForSelector('[data-testid="doc-inspector"]');
  await shot('19-document-redline');
  await click('mode-sbs');
  await shot('20-document-side-by-side');
  {
    const red = Buffer.from(await (await api('/change-requests/6/redline', 'david')).arrayBuffer());
    const xml = await (await JSZip.loadAsync(red)).file('word/document.xml')!.async('string');
    const cr6 = await json('/change-requests/6');
    const head = await parseDocx(await raw(cr6.head.id));
    assert(/<w:ins w:id="\d+" w:author="Marcus Chen"/.test(xml) && (await parseDocx(red)).blocks.map((b) => b.text).join('\n') === head.blocks.map((b) => b.text).join('\n'),
      'the redline .docx carries real tracked changes by the author, and accepting them all gives the draft');
  }
  await go('/cr/6');
  await click('approve');
  await click('submit-review');
  await mergeEnabled();
  await click('merge-button');
  await waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');

  await go('/cr/5');
  await click('resolve-conflicts');
  await page.waitForSelector('[data-testid="conflict"]');
  const dc = await page.$$('[data-testid="conflict"]');
  assert(dc.length === 2, '2 document conflicts: Term paragraph edited on both sides, Early access deleted vs edited');
  const finalTerm = 'The term of this Lease begins on the later of January 1, 2027 and the date Landlord delivers the Premises with the Landlord Work substantially complete (the “Commencement Date”) and ends on December 31, 2036, unless terminated earlier as provided in this Lease (the “Term”).';
  const ta = await dc[0].$('[data-testid="custom-input"]');
  await ta!.click();
  await new Promise((r) => setTimeout(r, 300));
  await ta!.evaluate((el) => (el as HTMLTextAreaElement).select());
  await ta!.type(finalTerm);
  await dc[1].$eval('[data-testid="option-delete"]', (b) => (b as HTMLElement).click());
  await waitText('2 of 2 decided');
  await shot('21-document-conflicts', true);
  await click('complete-merge');
  await waitText('Merged into Main as version');
  await page.waitForSelector('[data-testid="merge-verified"]');
  {
    const f = await json('/files/2');
    const d = await parseDocx(await raw(f.main.id));
    const texts = d.blocks.map((b) => b.text);
    assert(texts.includes(finalTerm), 'merged lease contains the typed Term wording');
    assert(!texts.some((t) => t.startsWith('Early access')), 'Early access paragraph deleted as decided');
    assert(texts.some((t) => t.startsWith('Renewal option. Tenant has two options')), 'non-conflicting renewal change merged automatically');
    assert(texts.some((t) => t.includes('successor dental practice')), 'earlier tenant redline (#6) still present');
    assert(d.blocks.find((b) => b.text === '2. Term')?.level === 1, 'heading styles preserved in the merged .docx');
  }
  await shot('22-document-merged-and-verified', true);

  // ------------------------------------------------------------ 5. a returned copy: stamped (lease) and unstamped (model)
  console.log('\nReturned copies: the tenant’s stamped copy, the lender’s unstamped copy');
  await go('/f/2');
  await click('place-copy');
  await upload('place-input', path.join(DEMO, 'Office Lease - tenant comments.docx'));
  await page.waitForSelector('[data-testid="place-result"]');
  await waitText('This copy was downloaded from Main version 2 (Sent to tenant)');
  await shot('23-returned-copy-recognised');
  ok('a stamped copy is placed exactly: “downloaded from Main version 2 (Sent to tenant)”');
  await type('place-message', 'Tenant’s counsel comments, received 24 Nov');
  await click('place-open');
  await page.waitForFunction(() => location.pathname.startsWith('/d/'));
  await page.waitForSelector('[data-testid="draft-summary"]');
  await waitText('2 paragraphs changed');
  const copyDraft = Number(page.url().split('/d/')[1]);
  const dj = await json(`/drafts/${copyDraft}`);
  assert(dj.base.number === 2 && dj.mainMoved, `the new draft starts from exactly what was sent (Main v${dj.base.number}) although Main is now v${dj.mainVersion.number}`);
  await click('ask-review');
  await type('cr-title', 'Tenant comments on the version sent 13 Nov');
  await click('open-cr');
  await page.waitForSelector('[data-testid="merge-box"]');
  await waitText('No conflicts with Main');
  await shot('24-returned-copy-change-request', true);
  ok('the returned copy is a change request against what was sent, and combines cleanly with later changes on Main');
  await go('/f/1');
  await click('place-copy');
  await upload('place-input', path.join(DEMO, 'Harbor Way Model - from lender.xlsx'));
  await page.waitForSelector('[data-testid="place-result"]');
  await waitText('No version stamp in this file. Best guess');
  await shot('25-unstamped-copy-best-guess');
  ok('an unstamped copy is matched to the closest version by content, stated as a guess');
  await page.keyboard.press('Escape');

  // ------------------------------------------------------------ 6. key outputs, rules, locked versions and "what changed since"
  console.log('\nKey outputs, impact rule settings, locked versions, what changed since');
  await go('/f/1');
  await page.waitForSelector('[data-testid="preview-grid"]');
  await clickText('.sheet-tab', 'Returns');
  await page.click('td[data-k="new:14:2"]');
  await click('make-output');
  await type('output-label', 'Average cash-on-cash');
  await click('save-output');
  await waitText('is now a key output');
  await click('tab-outputs');
  await page.waitForSelector('[data-testid="output-row"]');
  assert((await page.$$('[data-testid="output-row"]')).length === 6, 'a sixth key output was added from the Main view');
  await shot('26-key-outputs');
  await go('/w/1');
  await clickText('.tab', 'Rules');
  await page.waitForSelector('[data-testid="rule-bps"]');
  await shot('27-rules-impact-sign-off');
  const icId = (await json('/files/1')).versions.find((v: any) => v.tag === 'IC version').id;
  await go('/f/1');
  await click(`since-${icId}`);
  await page.waitForSelector('[data-testid="since-crs"]');
  await waitText('What changed since');
  const since = await json(`/files/1/since/${icId}`);
  assert(since.crs.length >= 5 && since.impact.rows.length === 6, `“What changed since IC version”: ${since.crs.length} change requests merged since; ${since.diff.summary}`);
  await shot('28-what-changed-since-ic-version');
  await go('/f/1');
  await click('tab-history');
  const newest = (await json('/files/1')).versions[0];
  await click(`lock-${newest.number}`);
  await type('lock-name', 'Sent to lender 26 Nov');
  await click('lock-save');
  await waitText('locked as');
  assert((await json('/files/1')).versions[0].locked, 'a Main version was named and locked from the history');

  // ------------------------------------------------------------ 7. compare two files with no workspace
  console.log('\nCompare two files (no workspace)');
  await go('/');
  await click('home-compare');
  await upload('compare-a', path.join(DEMO, 'Harbor Way Model - as sent.xlsx'));
  await upload('compare-b', path.join(DEMO, 'Harbor Way Model - edited.xlsx'));
  await page.waitForSelector('[data-testid="compare-result"]');
  const cmp = await page.$eval('[data-testid="compare-summary"]', (e) => (e as HTMLElement).innerText);
  assert(/1 input, 5 formulas/.test(cmp), `compare page: “${cmp}”`);
  await shot('29-compare-two-files');

  // ------------------------------------------------------------ 8. in-browser editor (lossless) and a failing check
  console.log('\nIn-browser editor and checks');
  await switchUser('priya');
  await go('/f/1');
  await click('start-draft');
  await type('draft-name', 'Rent growth sensitivity');
  await click('create-draft');
  await waitText('No changes yet');
  await click('edit-in-browser');
  await page.waitForSelector('[data-testid="editor-grid"]');
  await page.click('td[data-k="new:18:2"]');
  await type('formula-input', '3.5%');
  await page.keyboard.press('Enter');
  await type('edit-message', 'Rent growth 3.5% (broker survey)');
  await shot('30-in-browser-editor');
  await click('save-edits');
  await page.waitForFunction(() => /^\/d\/\d+$/.test(location.pathname));
  await waitText('cells changed');
  const s2 = await page.$eval('[data-testid="draft-summary"]', (e) => (e as HTMLElement).innerText);
  assert(/1 input/.test(s2), `editor saved a new version: “${s2}”`);
  const draftId2 = Number(page.url().split('/d/')[1]);
  const ed = await json(`/drafts/${draftId2}`);
  assert(ed.versions[0].write_mode === 'patch' && await hasChart(await raw(ed.head.id)), 'the browser edit patched the file; the chart is intact');
  const bad = Buffer.from(await (await api(`/drafts/${draftId2}/sample-edit?mistake=1`, 'priya')).arrayBuffer());
  const badPath = path.join(DATA, 'Harbor Way Model - with a mistake.xlsx');
  writeFileSync(badPath, bad);
  await upload('upload-input', badPath);
  await type('upload-message', 'Updated budget');
  await click('upload-submit');
  await waitText('formula');
  await click('ask-review');
  await type('cr-title', 'Rent growth 3.5% and 2027 budget');
  await click('open-cr');
  await page.waitForSelector('[data-testid="checks-card"]');
  await waitText('failing');
  await shot('31-failing-check-blocks-merge', true);
  const blockers = await post(`/change-requests/${page.url().split('/cr/')[1]}/merge-preview`, {});
  assert(blockers.blockers.some((b: string) => /check/.test(b)), `merge blocked: ${blockers.blockers.join(' ')}`);

  await browser.close();
  console.log(`\nAll ${results.filter((r) => r.startsWith('✔')).length} end-to-end checks passed. Screenshots in docs/screenshots/.`);
  writeFileSync(path.join(SHOTS, 'e2e-results.txt'), `${new Date().toISOString()}\n${results.join('\n')}\n`);
}

main()
  .catch((e) => { console.error('\nE2E FAILED:', e); process.exitCode = 1; })
  .finally(() => { shuttingDown = true; server?.kill(); process.exit(); });
