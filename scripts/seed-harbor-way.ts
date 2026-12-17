/**
 * Seeds the "120 Harbor Way Acquisition" workspace: a deal model and an office lease, and a
 * realistic history of change requests on both: merged ones, open ones that merge cleanly, and
 * open ones that conflict with later changes on Main.
 */
import {
  applyEdits,
  applyParagraphEdits,
  parseDocx,
  type Anchor,
  type CellEdit,
  type ParagraphEdit,
} from '../src/engine';
import type { Services } from '../src/server/services';
import { cellAnchor, paragraphAnchor, paragraphIndex } from './lib/anchors';
import { buildLease, buildModel } from './seed-files';

type SeedServices = Pick<Services, 'wf' | 'blobs'>;

const MODEL = 'Harbor Way Acquisition Model.xlsx';
const LEASE = 'Office Lease - Suite 410 (Brightline Dental).docx';

/** What the demo files are made from. */
export interface HarborWay {
  modelId: number;
  leaseId: number;
  /** the stamped copy of the lease sent to the tenant's counsel */
  leaseAsSent: Buffer;
  /** the model on Main before the lender term sheet, which the lender's copy comes from */
  modelBeforeLender: number;
}

/** A paragraph to change: found by how it starts, then reworded, deleted or followed by a new one. */
type DocChange =
  | { find: string; replace: [string, string] }
  | { find: string; delete: true }
  | { find: string; insertAfter: string };

async function headOf(services: SeedServices, draftId: number): Promise<Buffer> {
  const { wf, blobs } = services;
  return blobs.get(wf.version(wf.draft(draftId).headVersionId).blob);
}

/** A comment anchor on the paragraph of a lease draft's head version that starts with `prefix`. */
async function paragraphOfHead(
  services: SeedServices,
  draftId: number,
  prefix: string,
): Promise<Anchor> {
  const model = await parseDocx(await headOf(services, draftId));
  return paragraphAnchor(
    model.blocks.map((block) => block.text),
    prefix,
  );
}

/** A new version of a model draft: uploaded with the edits applied, or saved from the web editor. */
async function modelVersion(
  services: SeedServices,
  draftId: number,
  edits: CellEdit[],
  message: string,
  actor: string,
  source: 'upload' | 'editor' = 'upload',
): Promise<void> {
  const { wf } = services;
  if (source === 'editor') {
    await wf.editDraft(draftId, edits, message, actor);
    return;
  }
  const edited = await applyEdits(await headOf(services, draftId), edits);
  await wf.addDraftVersion(draftId, edited, message, actor, 'upload', MODEL);
}

function toParagraphEdit(paragraphs: string[], change: DocChange): ParagraphEdit {
  const index = paragraphIndex(paragraphs, change.find);
  if ('delete' in change) return { index, text: '', op: 'delete' };
  if ('insertAfter' in change) return { index, text: change.insertAfter, op: 'insertAfter' };
  const [from, to] = change.replace;
  if (!paragraphs[index].includes(from)) throw new Error(`Text not found: ${from}`);
  return { index, text: paragraphs[index].replace(from, to) };
}

/** A new version of a lease draft, uploaded with the paragraph changes applied. */
async function leaseVersion(
  services: SeedServices,
  draftId: number,
  changes: DocChange[],
  message: string,
  actor: string,
): Promise<void> {
  const head = await headOf(services, draftId);
  const paragraphs = (await parseDocx(head)).blocks.map((block) => block.text);
  const edits = changes.map((change) => toParagraphEdit(paragraphs, change));
  const edited = await applyParagraphEdits(head, edits);
  await services.wf.addDraftVersion(draftId, edited, message, actor, 'upload', LEASE);
}

export async function seedHarborWay(
  services: SeedServices,
  at: (iso: string) => void,
): Promise<HarborWay> {
  const { wf } = services;

  // -------------------------------------------------------------- workspace and files
  const ws = wf.createWorkspace(
    '120 Harbor Way Acquisition',
    'Medical office building, 62,000 SF, closing January 2027. Deal model and the Suite 410 lease with Brightline Dental.',
    {
      requiredApprovals: 1,
      requireChecks: true,
      // the deal team edits; the VP, the partner and counsel (who locks the lease) own it
      members: {
        elena: 'owner',
        sarah: 'owner',
        david: 'owner',
        priya: 'editor',
        marcus: 'editor',
      },
    },
  );
  const model = await wf.addFile(
    ws.id,
    MODEL,
    await buildModel(),
    'priya',
    'Model as presented at investment committee',
  );
  at('2026-11-12T09:20:00-08:00');
  const lease = await wf.addFile(
    ws.id,
    LEASE,
    await buildLease(),
    'david',
    'Landlord’s first draft',
  );
  // the numbers the investment committee looks at
  const keyOutputs = [
    { label: 'Levered IRR', sheet: 'Returns', r: 11, c: 2 },
    { label: 'Equity multiple', sheet: 'Returns', r: 13, c: 2 },
    { label: 'NPV at discount rate', sheet: 'Returns', r: 12, c: 2 },
    { label: 'Year-1 NOI', sheet: 'Cash Flow', r: 14, c: 2 },
    { label: 'Year-1 debt service coverage', sheet: 'Cash Flow', r: 20, c: 2 },
  ];
  for (const output of keyOutputs) await wf.addKeyOutput(model.id, output, 'priya');

  // -------------------------------------------------------------- Meridian renewal (model, merged)
  at('2026-11-12T10:30:00-08:00');
  let draft = wf.startDraft(model.id, 'Meridian renewal', 'priya');
  at('2026-11-12T11:05:00-08:00');
  await modelVersion(
    services,
    draft.id,
    [
      { kind: 'set', sheet: 'Rent Roll', addr: 'E7', input: '2032-03-31' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'F7', input: '49.5' },
    ],
    'Meridian renewal per signed LOI (5 years from April 2027)',
    'priya',
  );
  at('2026-11-12T11:10:00-08:00');
  let cr = await wf.openChangeRequest(
    draft.id,
    'Meridian Wealth renewal: 5 years at $49.50/SF',
    'Meridian signed the renewal LOI on 8 Nov. New expiry 31 Mar 2032, starting rent $49.50/SF with the usual 3% bumps. No TI, two months free already reflected in the purchase price adjustment.',
    ['elena'],
    'priya',
  );
  at('2026-11-12T13:40:00-08:00');
  let thread = await wf.addComment(
    cr.id,
    'Is $49.50 the starting rent or the average over the term?',
    cellAnchor('Rent Roll', 'F7'),
    null,
    'elena',
  );
  at('2026-11-12T14:02:00-08:00');
  await wf.addComment(
    cr.id,
    'Starting rent: 3% bumps thereafter, same as the rest of the roll.',
    null,
    thread.id,
    'priya',
  );
  at('2026-11-12T14:15:00-08:00');
  wf.resolveComment(thread.id, true, 'elena');
  await wf.review(
    cr.id,
    'approved',
    'Matches the LOI. Approved.',
    'elena',
    wf.draft(wf.cr(cr.id).draftId).headVersionId,
  );
  at('2026-11-12T14:20:00-08:00');
  await wf.merge(cr.id, {}, 'elena');

  // the model as approved by the investment committee
  at('2026-11-13T08:30:00-08:00');
  wf.lockVersion(wf.file(model.id).mainVersionId, 'IC version', 'elena');

  // -------------------------------------------------------------- Landlord comments round 1 (lease, merged)
  at('2026-11-13T09:00:00-08:00');
  draft = wf.startDraft(lease.id, 'Landlord comments round 1', 'david');
  at('2026-11-13T09:40:00-08:00');
  await leaseVersion(
    services,
    draft.id,
    [
      {
        find: 'Tenant shall pay annual base rent',
        replace: ['three percent (3%)', 'three and one-half percent (3.5%)'],
      },
      {
        find: 'Tenant shall use the Premises',
        replace: [
          'related administrative offices,',
          'related administrative offices, including dental laboratory work ancillary to the practice,',
        ],
      },
      {
        find: 'Each of the following is an event of default',
        replace: [
          'within five (5) days after written notice',
          'within three (3) business days after written notice',
        ],
      },
    ],
    'Landlord comments: rent bumps, use clause, payment default',
    'david',
  );
  at('2026-11-13T09:45:00-08:00');
  cr = await wf.openChangeRequest(
    draft.id,
    'Landlord comments, round 1',
    'Round 1 landlord comments from Harbor Way Owner’s counsel: 3.5% annual bumps, permitted lab use, shorter monetary cure period.',
    ['elena'],
    'david',
  );
  at('2026-11-13T11:30:00-08:00');
  await wf.addComment(
    cr.id,
    '3.5% bumps are above what the model assumes (3%). Fine for the lease; flagging so the model gets updated.',
    await paragraphOfHead(services, draft.id, 'Tenant shall pay annual base rent'),
    null,
    'elena',
  );
  at('2026-11-13T11:35:00-08:00');
  await wf.review(
    cr.id,
    'approved',
    'Business terms OK.',
    'elena',
    wf.draft(wf.cr(cr.id).draftId).headVersionId,
  );
  at('2026-11-13T11:40:00-08:00');
  await wf.merge(cr.id, {}, 'david');

  // the lease as sent to the tenant's counsel: locked, and the copy David emailed carries its version stamp
  at('2026-11-13T14:00:00-08:00');
  const sentLease = wf.lockVersion(wf.file(lease.id).mainVersionId, 'Sent to tenant', 'david');
  at('2026-11-13T14:05:00-08:00');
  const leaseAsSent = await wf.stampedDownload(sentLease.id, 'david');

  // -------------------------------------------------------------- Brightline Dental (model, open, merges cleanly)
  at('2026-11-16T10:00:00-08:00');
  const brightline = wf.startDraft(model.id, 'Brightline Dental lease', 'marcus');
  at('2026-11-16T10:45:00-08:00');
  await modelVersion(
    services,
    brightline.id,
    [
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
    ],
    'Added Brightline Dental (Suite 410) from the signed LOI; vacancy down to 5.5%',
    'marcus',
  );
  at('2026-11-16T10:50:00-08:00');
  cr = await wf.openChangeRequest(
    brightline.id,
    'Add Brightline Dental (Suite 410) and reduce vacancy to 5.5%',
    'Brightline signed the LOI for Suite 410: 2,150 SF, 5 years from 1 Jan 2027 at $52.00/SF. With the suite leased, occupancy goes above 93%, so I reduced the vacancy and credit loss assumption from 7.0% to 5.5%.',
    ['elena'],
    'marcus',
  );
  at('2026-11-16T15:10:00-08:00');
  thread = await wf.addComment(
    cr.id,
    '5.5% feels aggressive for a medical building with two roll-overs in year 2. Can we see 6.0%?',
    cellAnchor('Assumptions', 'B19'),
    null,
    'elena',
  );
  at('2026-11-16T15:30:00-08:00');
  await wf.addComment(
    cr.id,
    'Fair point. I left it at 5.5% because both roll-overs have renewal notices in hand. Happy to discuss before IC.',
    null,
    thread.id,
    'marcus',
  );

  // -------------------------------------------------------------- Refinance case (model, open, approved, will conflict)
  at('2026-11-17T09:30:00-08:00');
  const refinance = wf.startDraft(model.id, 'Refinance case', 'priya');
  at('2026-11-17T10:15:00-08:00');
  await modelVersion(
    services,
    refinance.id,
    [
      { kind: 'set', sheet: 'Assumptions', addr: 'B13', input: '6.25%' },
      { kind: 'set', sheet: 'Assumptions', addr: 'B11', input: '65%' },
      { kind: 'set', sheet: 'Assumptions', addr: 'B26', input: '6.00%' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'F5', input: '46' },
    ],
    'Refi terms from the Pacific Western quote; Coastal Title renewal at $46.00',
    'priya',
  );
  at('2026-11-17T10:20:00-08:00');
  cr = await wf.openChangeRequest(
    refinance.id,
    'Refinance case: 6.25% rate at 65% LTV',
    'Pacific Western quoted 6.25% fixed at 65% LTV. Also tightens the exit cap to 6.00% to match the broker opinion of value, and picks up the Coastal Title rent bump to $46.00/SF agreed last week.',
    ['elena'],
    'priya',
  );
  at('2026-11-18T09:00:00-08:00');
  await wf.review(
    cr.id,
    'approved',
    'Approved. Merge once the lender term sheet lands.',
    'elena',
    wf.draft(wf.cr(cr.id).draftId).headVersionId,
  );

  // -------------------------------------------------------------- Ten-year term (lease, open, approved, will conflict)
  at('2026-11-17T11:00:00-08:00');
  const tenYearTerm = wf.startDraft(lease.id, 'Ten-year term', 'elena');
  at('2026-11-17T11:30:00-08:00');
  await leaseVersion(
    services,
    tenYearTerm.id,
    [
      {
        find: 'The term of this Lease begins',
        replace: ['ends on December 31, 2031', 'ends on December 31, 2036'],
      },
      { find: 'Early access.', replace: ['thirty (30) days', 'forty-five (45) days'] },
      {
        find: 'Renewal option.',
        replace: [
          'one option to extend the Term for five (5) years',
          'two options to extend the Term, each for five (5) years,',
        ],
      },
    ],
    'Ten-year initial term per IC feedback',
    'elena',
  );
  at('2026-11-17T11:35:00-08:00');
  cr = await wf.openChangeRequest(
    tenYearTerm.id,
    'Extend initial term to ten years',
    'IC asked for a longer initial term to support the Brightline TI package. Ten years, two five-year renewals, and 45 days of early access for the dental build-out.',
    ['david'],
    'elena',
  );
  at('2026-11-18T10:00:00-08:00');
  await wf.review(
    cr.id,
    'approved',
    'Fine from a legal standpoint.',
    'david',
    wf.draft(wf.cr(cr.id).draftId).headVersionId,
  );

  // -------------------------------------------------------------- Tenant redline (lease, open, merges cleanly)
  at('2026-11-18T13:00:00-08:00');
  const redline = wf.startDraft(lease.id, 'Tenant redline: assignment', 'marcus');
  at('2026-11-18T13:40:00-08:00');
  await leaseVersion(
    services,
    redline.id,
    [
      {
        find: 'Tenant shall not assign this Lease',
        replace: [
          'condition or delay.',
          'condition or delay. Notwithstanding the foregoing, Tenant may assign this Lease or sublet the Premises without Landlord’s consent to an entity controlling, controlled by or under common control with Tenant, or to a successor dental practice acquiring substantially all of Tenant’s assets, provided Tenant gives Landlord at least fifteen (15) days’ prior written notice.',
        ],
      },
      {
        find: 'Tenant shall maintain commercial general liability',
        insertAfter:
          'Landlord and Tenant each waive claims against the other for damage to property to the extent covered by property insurance, and each shall cause its insurer to waive subrogation.',
      },
    ],
    'Tenant’s redline on assignment and insurance',
    'marcus',
  );
  at('2026-11-18T13:45:00-08:00');
  cr = await wf.openChangeRequest(
    redline.id,
    'Tenant redline: affiliate transfers and waiver of subrogation',
    'Brightline’s counsel asks for (1) permitted transfers to affiliates and to a successor practice and (2) a mutual waiver of subrogation. Both are market for a medical tenant of this size.',
    ['david'],
    'marcus',
  );
  at('2026-11-18T16:20:00-08:00');
  await wf.addComment(
    cr.id,
    'The successor-practice carve-out needs a net-worth test. I will propose language; otherwise this is acceptable.',
    await paragraphOfHead(services, redline.id, 'Tenant shall not assign this Lease'),
    null,
    'david',
  );

  // -------------------------------------------------------------- Lender term sheet (model, merged; conflicts with Refinance case)
  const modelBeforeLender = wf.file(model.id).mainVersionId;
  at('2026-11-19T09:00:00-08:00');
  draft = wf.startDraft(model.id, 'Lender term sheet', 'marcus');
  at('2026-11-19T09:20:00-08:00');
  await modelVersion(
    services,
    draft.id,
    [
      { kind: 'set', sheet: 'Assumptions', addr: 'B13', input: '6.10%' },
      {
        kind: 'set',
        sheet: 'Assumptions',
        addr: 'C13',
        input: 'fixed; Bank of the Pacific term sheet 18 Nov',
      },
    ],
    'Rate from the signed Bank of the Pacific term sheet',
    'marcus',
    'editor',
  );
  at('2026-11-19T09:25:00-08:00');
  cr = await wf.openChangeRequest(
    draft.id,
    'Lender term sheet: 6.10% fixed',
    'Bank of the Pacific signed term sheet: 6.10% fixed, 5-year term, 30-year amortization, 60% LTV.',
    ['elena'],
    'marcus',
  );
  at('2026-11-19T10:05:00-08:00');
  await wf.review(cr.id, 'approved', '', 'elena', wf.draft(wf.cr(cr.id).draftId).headVersionId);
  at('2026-11-19T10:10:00-08:00');
  await wf.merge(cr.id, {}, 'elena');

  // -------------------------------------------------------------- Coastal Title termination (model, merged; conflicts with Refinance case)
  at('2026-11-20T14:00:00-08:00');
  draft = wf.startDraft(model.id, 'Coastal Title termination', 'marcus');
  at('2026-11-20T14:30:00-08:00');
  await modelVersion(
    services,
    draft.id,
    [{ kind: 'deleteRow', sheet: 'Rent Roll', row: 5 }],
    'Coastal Title is exercising its early termination option at closing',
    'marcus',
  );
  at('2026-11-20T14:35:00-08:00');
  cr = await wf.openChangeRequest(
    draft.id,
    'Remove Coastal Title Co. (early termination at closing)',
    'Coastal Title delivered its termination notice; the termination fee is credited at closing. Removes the row from the rent roll.',
    ['elena', 'priya'],
    'marcus',
  );
  at('2026-11-20T15:00:00-08:00');
  await wf.addComment(
    cr.id,
    'This drops occupancy to about 83%. Should vacancy stay at 7% given the bigger vacant block?',
    null,
    null,
    'priya',
  );
  at('2026-11-20T15:20:00-08:00');
  await wf.review(
    cr.id,
    'approved',
    'Approved; we will revisit vacancy in the Brightline request.',
    'elena',
    wf.draft(wf.cr(cr.id).draftId).headVersionId,
  );
  at('2026-11-20T15:25:00-08:00');
  await wf.merge(cr.id, {}, 'elena');

  // -------------------------------------------------------------- Commencement mechanics (lease, merged; conflicts with Ten-year term)
  at('2026-11-21T09:30:00-08:00');
  draft = wf.startDraft(lease.id, 'Commencement mechanics', 'david');
  at('2026-11-21T10:10:00-08:00');
  await leaseVersion(
    services,
    draft.id,
    [
      {
        find: 'The term of this Lease begins',
        // a floating start needs a floating end: both sides change the end date, so the Term
        // stays a conflict with Ten-year term
        replace: [
          'begins on January 1, 2027 (the “Commencement Date”) and ends on December 31, 2031',
          'begins on the later of January 1, 2027 and the date Landlord delivers the Premises with the Landlord Work substantially complete (the “Commencement Date”) and ends on the last day of the sixtieth (60th) full calendar month after the Commencement Date',
        ],
      },
      { find: 'Early access.', delete: true },
      // the one sentence Ten-year term also edits (two options; this, full market rent): a
      // conflict with Ten-year term, as the Term is
      {
        find: 'Renewal option.',
        replace: ['95% of the then fair market rent', '100% of the then fair market rent'],
      },
    ],
    'Commencement tied to delivery; early access removed; renewal at full market rent',
    'david',
  );
  at('2026-11-21T10:15:00-08:00');
  cr = await wf.openChangeRequest(
    draft.id,
    'Commencement date tied to delivery; remove early access',
    'Ties commencement to delivery of the Landlord Work so we are not exposed to construction delays, and removes early access (insurance and liability concerns during our own works).',
    ['elena'],
    'david',
  );
  at('2026-11-21T11:00:00-08:00');
  await wf.review(cr.id, 'approved', '', 'elena', wf.draft(wf.cr(cr.id).draftId).headVersionId);
  at('2026-11-21T11:05:00-08:00');
  await wf.merge(cr.id, {}, 'david');

  // -------------------------------------------------------------- sign-off rule keyed on impact
  at('2026-11-22T09:00:00-08:00');
  wf.updateWorkspaceSettings(ws.id, { impactBps: 50, impactApprover: 'sarah' });
  wf.event(
    'workspace.rules_changed',
    'elena',
    { workspace: ws.id },
    {
      text: 'A move of more than 50 bps in a percentage key output now needs approval from Sarah Whitfield (Managing Partner).',
    },
  );

  return { modelId: model.id, leaseId: lease.id, leaseAsSent, modelBeforeLender };
}
