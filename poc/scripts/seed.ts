/**
 * Seeds a ready-to-demo workspace: four people, a real-estate acquisition model
 * and an office lease, and a realistic history of change requests on both:
 *   merged ones, open ones that merge cleanly, and open ones that conflict with
 *   later changes on Main.
 *
 *   npm run seed            (only if no database exists yet)
 *   npm run reset           (wipe data/ and seed again)
 */
import { existsSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { DATA_DIR } from '../src/server/db';
import { createServices } from '../src/server/services';
import { applyEdits, type CellEdit } from '../src/engine/xlsx/write';
import { applyParagraphEdits, type ParagraphEdit } from '../src/engine/docx/write';
import { parseDocx } from '../src/engine/docx/parse';
import { sampleEditDocx, sampleEditXlsx } from '../src/server/demo';
import { buildLease, buildModel } from './seed-files';
import { seedPortfolio } from './seed-portfolio';
import { baseConfig, buildBayview } from './lib/bayview';
import { bayview as Bv } from './lib/scenarios';

const force = process.argv.includes('--force');
const dbFile = path.join(DATA_DIR, 'countersign.db');
if (existsSync(dbFile) && !force) {
  console.log('Database already seeded (use `npm run reset` to start over).');
  process.exit(0);
}
if (force) rmSync(DATA_DIR, { recursive: true, force: true });
mkdirSync(DATA_DIR, { recursive: true });

const { db, wf, storage } = createServices();

let clock = new Date('2026-11-12T09:05:00-08:00');
db.clock = () => clock;
const at = (iso: string) => { clock = new Date(iso); };

// ------------------------------------------------------------------ people
const people = [
  ['priya', 'Priya Raman', 'Analyst', 'Acquisitions', 'PR', '#2563eb'],
  ['marcus', 'Marcus Chen', 'Associate', 'Acquisitions', 'MC', '#0d9488'],
  ['elena', 'Elena Vasquez', 'Vice President', 'Acquisitions', 'EV', '#9333ea'],
  ['david', 'David Okafor', 'General Counsel', 'Legal', 'DO', '#c2410c'],
  ['sarah', 'Sarah Whitfield', 'Managing Partner', 'Investment Committee', 'SW', '#b45309'],
];
for (const p of people) db.run('INSERT INTO users (id, name, title, team, initials, color) VALUES (?,?,?,?,?,?)', ...p);

// ------------------------------------------------------------------ helpers
const MODEL = 'Harbor Way Acquisition Model.xlsx';
const LEASE = 'Office Lease - Suite 410 (Brightline Dental).docx';

async function headBuf(draftId: number) {
  return storage.get(wf.version(wf.draft(draftId).head_version_id).blob);
}
async function xlsxVersion(draftId: number, edits: CellEdit[], message: string, actor: string, source: 'upload' | 'editor' = 'upload') {
  if (source === 'editor') return wf.editDraft(draftId, edits, message, actor);
  const buf = await applyEdits(await headBuf(draftId), edits);
  return wf.addDraftVersion(draftId, buf, message, actor, 'upload', MODEL);
}
type DocChange = { find: string; replace?: [string, string]; delete?: true; insertAfter?: string };
async function docVersion(draftId: number, changes: DocChange[], message: string, actor: string) {
  const buf = await headBuf(draftId);
  const m = await parseDocx(buf);
  const edits: ParagraphEdit[] = changes.map((c) => {
    const index = m.blocks.findIndex((b) => b.text.startsWith(c.find));
    if (index < 0) throw new Error(`Paragraph not found: ${c.find}`);
    if (c.delete) return { index, text: '', op: 'delete' };
    if (c.insertAfter) return { index, text: c.insertAfter, op: 'insertAfter' };
    const [from, to] = c.replace!;
    if (!m.blocks[index].text.includes(from)) throw new Error(`Text not found: ${from}`);
    return { index, text: m.blocks[index].text.replace(from, to) };
  });
  return wf.addDraftVersion(draftId, await applyParagraphEdits(buf, edits), message, actor, 'upload', LEASE);
}
async function blockIndex(draftId: number, prefix: string) {
  const m = await parseDocx(await headBuf(draftId));
  const i = m.blocks.findIndex((b) => b.text.startsWith(prefix));
  if (i < 0) throw new Error(`Paragraph not found: ${prefix}`);
  return { block: i, excerpt: m.blocks[i].text.slice(0, 80) };
}
const cell = (sheet: string, addr: string) => {
  const m = /^([A-Z]+)(\d+)$/.exec(addr)!;
  return { sheet, addr, r: +m[2], c: m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) };
};

// ------------------------------------------------------------------ workspace & files
const ws = wf.createWorkspace(
  '120 Harbor Way Acquisition',
  'Medical office building, 62,000 SF, closing January 2027. Deal model and the Suite 410 lease with Brightline Dental.',
  { requiredApprovals: 1, requireChecks: true },
);
const model = await wf.addFile(ws.id, MODEL, await buildModel(), 'priya', 'Model as presented at investment committee');
at('2026-11-12T09:20:00-08:00');
const lease = await wf.addFile(ws.id, LEASE, await buildLease(), 'david', 'Landlord’s first draft');
// the numbers the investment committee looks at
for (const [label, sheet, r, c] of [
  ['Levered IRR', 'Returns', 11, 2],
  ['Equity multiple', 'Returns', 13, 2],
  ['NPV at discount rate', 'Returns', 12, 2],
  ['Year-1 NOI', 'Cash Flow', 14, 2],
  ['Year-1 debt service coverage', 'Cash Flow', 20, 2],
] as const) await wf.addKeyOutput(model.id, { label, sheet, r, c }, 'priya');

// ------------------------------------------------------------------ CR: Meridian renewal (xlsx, merged)
at('2026-11-12T10:30:00-08:00');
let d = wf.startDraft(model.id, 'Meridian renewal', 'priya');
at('2026-11-12T11:05:00-08:00');
await xlsxVersion(d.id, [
  { kind: 'set', sheet: 'Rent Roll', addr: 'E7', input: '2032-03-31' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'F7', input: '49.5' },
], 'Meridian renewal per signed LOI (5 years from April 2027)', 'priya');
at('2026-11-12T11:10:00-08:00');
let cr = await wf.openChangeRequest(d.id, 'Meridian Wealth renewal: 5 years at $49.50/SF',
  'Meridian signed the renewal LOI on 8 Nov. New expiry 31 Mar 2032, starting rent $49.50/SF with the usual 3% bumps. No TI, two months free already reflected in the purchase price adjustment.',
  ['elena'], 'priya');
at('2026-11-12T13:40:00-08:00');
let c = wf.addComment(cr.id, 'Is $49.50 the starting rent or the average over the term?', cell('Rent Roll', 'F7'), null, 'elena');
at('2026-11-12T14:02:00-08:00');
wf.addComment(cr.id, 'Starting rent: 3% bumps thereafter, same as the rest of the roll.', null, c.id, 'priya');
at('2026-11-12T14:15:00-08:00');
wf.resolveComment(c.id, true, 'elena');
await wf.review(cr.id, 'approved', 'Matches the LOI. Approved.', 'elena');
at('2026-11-12T14:20:00-08:00');
await wf.merge(cr.id, {}, 'elena');

// the model as approved by the investment committee
at('2026-11-13T08:30:00-08:00');
wf.lockVersion(wf.file(model.id).main_version_id, 'IC version', 'elena');

// ------------------------------------------------------------------ CR: Landlord comments round 1 (docx, merged)
at('2026-11-13T09:00:00-08:00');
d = wf.startDraft(lease.id, 'Landlord comments round 1', 'david');
at('2026-11-13T09:40:00-08:00');
await docVersion(d.id, [
  { find: 'Tenant shall pay annual base rent', replace: ['three percent (3%)', 'three and one-half percent (3.5%)'] },
  { find: 'Tenant shall use the Premises', replace: ['related administrative offices,', 'related administrative offices, including dental laboratory work ancillary to the practice,'] },
  { find: 'Each of the following is an event of default', replace: ['within five (5) days after written notice', 'within three (3) business days after written notice'] },
], 'Landlord comments: rent bumps, use clause, payment default', 'david');
at('2026-11-13T09:45:00-08:00');
cr = await wf.openChangeRequest(d.id, 'Landlord comments, round 1',
  'Round 1 landlord comments from Harbor Way Owner’s counsel: 3.5% annual bumps, permitted lab use, shorter monetary cure period.', ['elena'], 'david');
at('2026-11-13T11:30:00-08:00');
wf.addComment(cr.id, '3.5% bumps are above what the model assumes (3%). Fine for the lease; flagging so the model gets updated.', await blockIndex(d.id, 'Tenant shall pay annual base rent'), null, 'elena');
at('2026-11-13T11:35:00-08:00');
await wf.review(cr.id, 'approved', 'Business terms OK.', 'elena');
at('2026-11-13T11:40:00-08:00');
await wf.merge(cr.id, {}, 'david');

// the lease as sent to the tenant's counsel: locked, and the copy David emailed carries its version stamp
at('2026-11-13T14:00:00-08:00');
const sentLease = wf.lockVersion(wf.file(lease.id).main_version_id, 'Sent to tenant', 'david');
at('2026-11-13T14:05:00-08:00');
const leaseAsSent = await wf.stampedDownload(sentLease.id, 'david');

// ------------------------------------------------------------------ CR: Brightline Dental (xlsx, open, merges cleanly)
at('2026-11-16T10:00:00-08:00');
const dBright = wf.startDraft(model.id, 'Brightline Dental lease', 'marcus');
at('2026-11-16T10:45:00-08:00');
await xlsxVersion(dBright.id, [
  { kind: 'insertRow', sheet: 'Rent Roll', row: 10 },
  { kind: 'set', sheet: 'Rent Roll', addr: 'A10', input: 'Brightline Dental Group' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'B10', input: "'410" },
  { kind: 'set', sheet: 'Rent Roll', addr: 'C10', input: '2150' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'D10', input: '2027-01-01' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'E10', input: '2031-12-31' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'F10', input: '52' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'G10', input: '=C10*F10' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'H10', input: '=G10/$G$12' },
  { kind: 'set', sheet: 'Assumptions', addr: 'B19', input: '5.5%' },
], 'Added Brightline Dental (Suite 410) from the signed LOI; vacancy down to 5.5%', 'marcus');
at('2026-11-16T10:50:00-08:00');
const crBright = await wf.openChangeRequest(dBright.id, 'Add Brightline Dental (Suite 410) and reduce vacancy to 5.5%',
  'Brightline signed the LOI for Suite 410: 2,150 SF, 5 years from 1 Jan 2027 at $52.00/SF. With the suite leased, occupancy goes above 93%, so I reduced the vacancy and credit loss assumption from 7.0% to 5.5%.',
  ['elena'], 'marcus');
at('2026-11-16T15:10:00-08:00');
c = wf.addComment(crBright.id, '5.5% feels aggressive for a medical building with two roll-overs in year 2. Can we see 6.0%?', cell('Assumptions', 'B19'), null, 'elena');
at('2026-11-16T15:30:00-08:00');
wf.addComment(crBright.id, 'Fair point. I left it at 5.5% because both roll-overs have renewal notices in hand. Happy to discuss before IC.', null, c.id, 'marcus');

// ------------------------------------------------------------------ CR: Refinance case (xlsx, open, approved, will conflict)
at('2026-11-17T09:30:00-08:00');
const dRefi = wf.startDraft(model.id, 'Refinance case', 'priya');
at('2026-11-17T10:15:00-08:00');
await xlsxVersion(dRefi.id, [
  { kind: 'set', sheet: 'Assumptions', addr: 'B13', input: '6.25%' },
  { kind: 'set', sheet: 'Assumptions', addr: 'B11', input: '65%' },
  { kind: 'set', sheet: 'Assumptions', addr: 'B26', input: '6.00%' },
  { kind: 'set', sheet: 'Rent Roll', addr: 'F5', input: '46' },
], 'Refi terms from the Pacific Western quote; Coastal Title renewal at $46.00', 'priya');
at('2026-11-17T10:20:00-08:00');
const crRefi = await wf.openChangeRequest(dRefi.id, 'Refinance case: 6.25% rate at 65% LTV',
  'Pacific Western quoted 6.25% fixed at 65% LTV. Also tightens the exit cap to 6.00% to match the broker opinion of value, and picks up the Coastal Title rent bump to $46.00/SF agreed last week.',
  ['elena'], 'priya');
at('2026-11-18T09:00:00-08:00');
await wf.review(crRefi.id, 'approved', 'Approved. Merge once the lender term sheet lands.', 'elena');

// ------------------------------------------------------------------ CR: Ten-year term (docx, open, approved, will conflict)
at('2026-11-17T11:00:00-08:00');
const dTerm = wf.startDraft(lease.id, 'Ten-year term', 'elena');
at('2026-11-17T11:30:00-08:00');
await docVersion(dTerm.id, [
  { find: 'The term of this Lease begins', replace: ['ends on December 31, 2031', 'ends on December 31, 2036'] },
  { find: 'Early access.', replace: ['thirty (30) days', 'forty-five (45) days'] },
  { find: 'Renewal option.', replace: ['one option to extend the Term for five (5) years', 'two options to extend the Term, each for five (5) years,'] },
], 'Ten-year initial term per IC feedback', 'elena');
at('2026-11-17T11:35:00-08:00');
const crTerm = await wf.openChangeRequest(dTerm.id, 'Extend initial term to ten years',
  'IC asked for a longer initial term to support the Brightline TI package. Ten years, two five-year renewals, and 45 days of early access for the dental build-out.', ['david'], 'elena');
at('2026-11-18T10:00:00-08:00');
await wf.review(crTerm.id, 'approved', 'Fine from a legal standpoint.', 'david');

// ------------------------------------------------------------------ CR: Tenant redline (docx, open, merges cleanly)
at('2026-11-18T13:00:00-08:00');
const dAssign = wf.startDraft(lease.id, 'Tenant redline: assignment', 'marcus');
at('2026-11-18T13:40:00-08:00');
await docVersion(dAssign.id, [
  { find: 'Tenant shall not assign this Lease', replace: ['condition or delay.', 'condition or delay. Notwithstanding the foregoing, Tenant may assign this Lease or sublet the Premises without Landlord’s consent to an entity controlling, controlled by or under common control with Tenant, or to a successor dental practice acquiring substantially all of Tenant’s assets, provided Tenant gives Landlord at least fifteen (15) days’ prior written notice.'] },
  { find: 'Tenant shall maintain commercial general liability', insertAfter: 'Landlord and Tenant each waive claims against the other for damage to property to the extent covered by property insurance, and each shall cause its insurer to waive subrogation.' },
], 'Tenant’s redline on assignment and insurance', 'marcus');
at('2026-11-18T13:45:00-08:00');
const crAssign = await wf.openChangeRequest(dAssign.id, 'Tenant redline: affiliate transfers and waiver of subrogation',
  'Brightline’s counsel asks for (1) permitted transfers to affiliates and to a successor practice and (2) a mutual waiver of subrogation. Both are market for a medical tenant of this size.', ['david'], 'marcus');
at('2026-11-18T16:20:00-08:00');
wf.addComment(crAssign.id, 'The successor-practice carve-out needs a net-worth test. I will propose language; otherwise this is acceptable.', await blockIndex(dAssign.id, 'Tenant shall not assign this Lease'), null, 'david');

// ------------------------------------------------------------------ CR: Lender term sheet (xlsx, merged; conflicts with Refinance case)
const modelBeforeLender = wf.file(model.id).main_version_id;
at('2026-11-19T09:00:00-08:00');
d = wf.startDraft(model.id, 'Lender term sheet', 'marcus');
at('2026-11-19T09:20:00-08:00');
await xlsxVersion(d.id, [
  { kind: 'set', sheet: 'Assumptions', addr: 'B13', input: '6.10%' },
  { kind: 'set', sheet: 'Assumptions', addr: 'C13', input: 'fixed; Bank of the Pacific term sheet 18 Nov' },
], 'Rate from the signed Bank of the Pacific term sheet', 'marcus', 'editor');
at('2026-11-19T09:25:00-08:00');
cr = await wf.openChangeRequest(d.id, 'Lender term sheet: 6.10% fixed', 'Bank of the Pacific signed term sheet: 6.10% fixed, 5-year term, 30-year amortization, 60% LTV.', ['elena'], 'marcus');
at('2026-11-19T10:05:00-08:00');
await wf.review(cr.id, 'approved', '', 'elena');
at('2026-11-19T10:10:00-08:00');
await wf.merge(cr.id, {}, 'elena');

// ------------------------------------------------------------------ CR: Coastal Title termination (xlsx, merged; conflicts with Refinance case)
at('2026-11-20T14:00:00-08:00');
d = wf.startDraft(model.id, 'Coastal Title termination', 'marcus');
at('2026-11-20T14:30:00-08:00');
await xlsxVersion(d.id, [{ kind: 'deleteRow', sheet: 'Rent Roll', row: 5 }], 'Coastal Title is exercising its early termination option at closing', 'marcus');
at('2026-11-20T14:35:00-08:00');
cr = await wf.openChangeRequest(d.id, 'Remove Coastal Title Co. (early termination at closing)',
  'Coastal Title delivered its termination notice; the termination fee is credited at closing. Removes the row from the rent roll.', ['elena', 'priya'], 'marcus');
at('2026-11-20T15:00:00-08:00');
wf.addComment(cr.id, 'This drops occupancy to about 83%. Should vacancy stay at 7% given the bigger vacant block?', null, null, 'priya');
at('2026-11-20T15:20:00-08:00');
await wf.review(cr.id, 'approved', 'Approved; we will revisit vacancy in the Brightline request.', 'elena');
at('2026-11-20T15:25:00-08:00');
await wf.merge(cr.id, {}, 'elena');

// ------------------------------------------------------------------ CR: Commencement mechanics (docx, merged; conflicts with Ten-year term)
at('2026-11-21T09:30:00-08:00');
d = wf.startDraft(lease.id, 'Commencement mechanics', 'david');
at('2026-11-21T10:10:00-08:00');
await docVersion(d.id, [
  { find: 'The term of this Lease begins', replace: ['begins on January 1, 2027 (the “Commencement Date”)', 'begins on the later of January 1, 2027 and the date Landlord delivers the Premises with the Landlord Work substantially complete (the “Commencement Date”)'] },
  { find: 'Early access.', delete: true },
], 'Commencement tied to delivery; early access removed', 'david');
at('2026-11-21T10:15:00-08:00');
cr = await wf.openChangeRequest(d.id, 'Commencement date tied to delivery; remove early access',
  'Ties commencement to delivery of the Landlord Work so we are not exposed to construction delays, and removes early access (insurance and liability concerns during our own works).', ['elena'], 'david');
at('2026-11-21T11:00:00-08:00');
await wf.review(cr.id, 'approved', '', 'elena');
at('2026-11-21T11:05:00-08:00');
await wf.merge(cr.id, {}, 'david');

// ------------------------------------------------------------------ sign-off rule keyed on impact
at('2026-11-22T09:00:00-08:00');
wf.updateWorkspaceSettings(ws.id, { impactBps: 50, impactApprover: 'sarah' });
wf.event('workspace.rules_changed', 'elena', { workspace: ws.id }, { text: 'A move of more than 50 bps in a percentage key output now needs approval from Sarah Whitfield (Managing Partner).' });

// ------------------------------------------------------------------ more deals: a large portfolio model and a fund budget
const more = await seedPortfolio(wf, at);

// ------------------------------------------------------------------ demo files for "download, edit in Excel, upload"
const demoDir = path.resolve(process.cwd(), 'demo-files');
mkdirSync(demoDir, { recursive: true });
// two large workbooks for the "compare two files" page
{
  const ic = baseConfig();
  writeFileSync(path.join(demoDir, 'Bayview Portfolio Model - IC memo.xlsx'), await buildBayview(ic));
  writeFileSync(path.join(demoDir, 'Bayview Portfolio Model - IC refresh.xlsx'), await buildBayview(Bv.everything(Bv.floating(Bv.tidy(Bv.estoppels(ic))))));
}
void more;
at('2026-11-24T10:00:00-08:00');
const mainModelId = wf.file(model.id).main_version_id;
const mainModel = await wf.stampedDownload(mainModelId, 'marcus'); // as downloaded by Marcus
const mainLease = await wf.stampedDownload(wf.file(lease.id).main_version_id, 'david');
writeFileSync(path.join(demoDir, 'Harbor Way Model - as sent.xlsx'), mainModel);
writeFileSync(path.join(demoDir, 'Harbor Way Model - edited.xlsx'), await sampleEditXlsx(mainModel));
writeFileSync(path.join(demoDir, 'Harbor Way Model - with a mistake.xlsx'), await sampleEditXlsx(mainModel, { mistake: true }));
writeFileSync(path.join(demoDir, 'Office Lease - edited.docx'), await sampleEditDocx(mainLease));
// what came back from the tenant's counsel: the stamped "Sent to tenant" copy, edited in Word
writeFileSync(path.join(demoDir, 'Office Lease - as sent to tenant.docx'), leaseAsSent);
{
  const m = await parseDocx(leaseAsSent);
  const idx = (p: string) => m.blocks.findIndex((b) => b.text.startsWith(p));
  const ti = idx('Landlord shall provide a tenant improvement allowance'), ab = idx('Base rent for the first two (2) months'), use = idx('Tenant shall use the Premises');
  const back = await applyParagraphEdits(leaseAsSent, [
    { index: ti, text: m.blocks[ti].text.replace('$55.00 per rentable square foot', '$65.00 per rentable square foot').replace('twelve (12) months', 'eighteen (18) months') },
    { index: ab, text: m.blocks[ab].text.replace('first two (2) months', 'first three (3) months') },
  ]);
  void use;
  writeFileSync(path.join(demoDir, 'Office Lease - tenant comments.docx'), back);
}
// what came back from the lender: an old copy of the model (no stamp: it went out before stamping), with their edits
{
  const raw = await storage.get(wf.version(modelBeforeLender).blob);
  writeFileSync(path.join(demoDir, 'Harbor Way Model - from lender.xlsx'), await applyEdits(raw, [
    { kind: 'set', sheet: 'Assumptions', addr: 'B11', input: '55%' },
    { kind: 'set', sheet: 'Assumptions', addr: 'B14', input: '25' },
  ]));
}

// what each change request contains, stored once so lists and the "each kind of change" index load instantly
for (const r of db.all('SELECT d.base_version_id AS b, d.head_version_id AS h FROM change_requests cr JOIN drafts d ON d.id = cr.draft_id')) {
  await wf.diffSummary(r.b, r.h);
}

db.clock = () => new Date();
const counts =db.get<{ crs: number; open: number }>("SELECT COUNT(*) AS crs, SUM(status = 'open') AS open FROM change_requests")!;
const wsCount = db.get<{ n: number }>('SELECT COUNT(*) AS n FROM workspaces')!.n;
const fileCount = db.get<{ n: number }>('SELECT COUNT(*) AS n FROM files')!.n;
console.log(`Seeded: ${people.length} people, ${wsCount} workspaces, ${fileCount} files, ${counts.crs} change requests (${counts.open} open). Demo files in demo-files/.`);
void crBright; void crAssign;
