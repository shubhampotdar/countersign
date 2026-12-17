/**
 * Finds the seeded change requests the video uses, and adds the one example the seed does not have, in the
 * private copy of the app only (VIDEO_PORT, work/data), through the app's own API (the call its document editor
 * makes). The people are the demo's fictional users; each call carries a demo session as that person.
 *
 *  - Lease change request "Landlord comments" on the Harbor Way lease, by Marcus Chen: words deleted and inserted
 *    in one paragraph, words inserted in another, a new paragraph and a removed paragraph. Reviewer: David Okafor.
 *    (The seeded Harbor Way lease requests have no removed paragraph.)
 *
 * With --readme, for the README's GIFs and stills only (the video does not show it, and its lease
 * chapter expects Main as seeded):
 *
 *  - Lease change request "Tenant comments: allowance window, expense cap", whose draft and Main each
 *    changed a different sentence of the same two paragraphs, so its merge combines them and its
 *    merge page lists them. Each side also changed a paragraph the other did not (Notices on Main,
 *    Default in the draft), and both changed the renewal notice period, differently: one conflict to
 *    decide. Main's side is merged first, as a change request of its own.
 *
 * Writes work/prepared.json with the ids capture.mjs and gifs.mjs need.
 *
 *   node scripts/prepare.mjs [--readme]
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs } from 'node:util';
import { WORK } from './lib/config.mjs';
import { approve, get, mergeNow, newDraft, openRequest, post, replaceWords } from './lib/api.mjs';

/** seeded change requests, found by title so a reseed with other ids still works */
const SEEDED = {
  refinance: 'Refinance case', // Harbor Way #4: the /cr/4/changes tour, outputs, approval, conflicts, merge
  everyKind: 'Every kind of change', // Bayview #13: all kinds in one request, filter chips, Previous / Next
  exitValue: 'Fix exit value', // Bayview #5: one formula changed (the cell comment)
  typedOver: 'Use the property manager', // Bayview #6: formulas typed over, a failing check blocks the merge
  purchaseAgreement: 'Purchase agreement: seller', // Bayview #12: a moved paragraph (GIFs)
  brightline: 'Add Brightline Dental', // Harbor Way #3: outputs, checks and the impact rule (README still)
};

/**
 * Lease paragraphs no seeded or prepared request touches. Two of two sentences each: Main changes the
 * first sentence of each and the draft the second, so they are combined, not a conflict. Notices only
 * on Main and Default only in the draft, so the merge also takes a paragraph from each side. And the
 * renewal option on both, to different periods: a conflict.
 */
const COMBINED = {
  main: [
    {
      starts: 'Landlord shall provide a tenant improvement allowance',
      from: '$55.00',
      to: '$60.00',
    },
    {
      starts: 'Tenant shall pay its proportionate share',
      from: 'calendar year 2027',
      to: 'calendar year 2026',
    },
    {
      starts: 'Notices must be in writing',
      from: 'Attention: Asset Manager',
      to: 'Attention: General Counsel',
    },
    { starts: 'Renewal option.', from: 'nine (9) months', to: 'twelve (12) months' },
  ],
  draft: [
    {
      starts: 'Landlord shall provide a tenant improvement allowance',
      from: 'twelve (12) months',
      to: 'eighteen (18) months',
    },
    {
      starts: 'Tenant shall pay its proportionate share',
      from: 'five percent (5%)',
      to: 'four percent (4%)',
    },
    {
      starts: 'Each of the following is an event of default',
      from: 'three (3) business days',
      to: 'five (5) business days',
    },
    { starts: 'Renewal option.', from: 'nine (9) months', to: 'six (6) months' },
  ],
};

/** The README's combined-paragraph example on the lease (see the top of this file); its request's id. */
async function prepareCombined(leaseId) {
  // the draft starts from Main as it is now, before Main's side lands
  const draft = await newDraft(leaseId, 'Tenant comments');
  const mainSide = await newDraft(leaseId, 'Lender comments');
  await replaceWords(mainSide, COMBINED.main, 'Lender comments: allowance and base year');
  const lenderCr = await openRequest(
    mainSide,
    'Lender comments: allowance and base year',
    'The lender asked for the larger allowance, a 2026 base year, notices to its counsel and a year’s notice of renewal.',
    ['elena'],
  );
  await approve(lenderCr, ['elena']);
  await mergeNow(lenderCr, 'marcus');
  await replaceWords(draft, COMBINED.draft, 'Tenant comments: allowance window, expense cap');
  const cr = await openRequest(
    draft,
    'Tenant comments: allowance window, expense cap',
    'The tenant asked for eighteen months to use the allowance, a 4% cap on controllable expenses, five business days to pay after notice and six months’ notice of renewal.',
    ['elena'],
  );
  const preview = await post(`/change-requests/${cr}/merge-preview`, {}, 'elena');
  const combined = preview.combinedCount ?? preview.combined?.length ?? 0;
  const conflicts = preview.conflictCount ?? preview.conflicts?.length ?? 0;
  if (combined !== 2 || conflicts !== 1)
    throw new Error(
      `the combined example has ${combined} combined paragraphs and ${conflicts} conflicts, not 2 and 1`,
    );
  return cr;
}

export async function prepare({ readme = false } = {}) {
  const boot = await get('/bootstrap');
  const wsIds = (boot.workspaces ?? []).map((w) => w.id);
  const workspaces = [];
  for (const id of wsIds.length ? wsIds : [1, 2, 3]) {
    try {
      workspaces.push(await get(`/workspaces/${id}`));
    } catch {}
  }
  const requests = workspaces.flatMap((w) =>
    w.requests.map((r) => ({ ...r, workspace: w.workspace.name })),
  );
  const ids = {};
  for (const [k, title] of Object.entries(SEEDED)) {
    const r = requests.find((x) => x.title.startsWith(title));
    if (!r) throw new Error(`seeded change request not found: "${title}"`);
    ids[k] = r.id;
  }
  const harbor = workspaces.find((w) => w.workspace.name.includes('Harbor Way'));
  ids.harborWorkspace = harbor.workspace.id;
  const lease = harbor.files.find((f) => f.name.endsWith('.docx'));
  ids.leaseFile = lease.id;

  // ------------------------------------------------------------ lease: inserted and deleted words, new and removed paragraphs
  const d2 = await post(`/files/${lease.id}/drafts`, { name: 'Landlord comments' });
  const draft2 = d2.draft?.id ?? d2.id;
  const dj = await get(`/drafts/${draft2}`);
  const view = await get(`/versions/${dj.head.id}/view`);
  const blocks = (view.model?.blocks ?? view.blocks).map((b) => b.text);
  const find = (prefix) => {
    const i = blocks.findIndex((t) => t.startsWith(prefix));
    if (i < 0) throw new Error(`lease paragraph not found: ${prefix}`);
    return i;
  };
  const rent = find('Tenant shall pay annual base rent');
  const abatement = find('Base rent for the first two');
  const insurance = find('Tenant shall maintain commercial general liability');
  const rep = (i, a, b) => {
    if (!blocks[i].includes(a)) throw new Error(`"${a}" not in paragraph ${i}`);
    return blocks[i].replace(a, b);
  };
  const docEdits = [
    { index: rent, text: rep(rent, '$52.00', '$53.50') },
    {
      index: rent,
      op: 'insertAfter',
      text: 'Security deposit. On signing, Tenant shall deposit $9,600 with Landlord as security for its obligations under this Lease, to be returned within thirty (30) days after the end of the Term, less any amounts applied to cure a default.',
    },
    { index: abatement, op: 'delete', text: '' },
    {
      index: insurance,
      text: rep(
        insurance,
        '$2,000,000 per occurrence',
        '$2,000,000 per occurrence, umbrella liability insurance of not less than $5,000,000',
      ),
    },
  ];
  await post(`/drafts/${draft2}/doc-edits`, {
    blocks: docEdits,
    headVersionId: dj.head.id,
    message: 'Landlord comments: rent, deposit, abatement, umbrella cover',
  });
  const cr2 = await post(`/drafts/${draft2}/change-request`, {
    title: 'Landlord comments: rent, security deposit, umbrella cover',
    description:
      'Ownership asked for $53.50/SF in exchange for dropping the two months of free rent, a one-month security deposit, and umbrella liability cover in line with the other medical tenants.',
    reviewers: ['david'],
  });
  ids.leaseCr = cr2.id ?? cr2.cr?.id;
  if (readme) ids.leaseCombined = await prepareCombined(lease.id);
  writeFileSync(path.join(WORK, 'prepared.json'), JSON.stringify(ids, null, 2));
  console.log('prepared', ids);
  for (const k of ['refinance', 'everyKind', 'exitValue', 'typedOver', 'leaseCr']) {
    const cr = await get(`/change-requests/${ids[k]}`, 'elena');
    console.log(
      `  ${k}: /cr/${ids[k]} #${cr.cr.number} ${cr.cr.title.slice(0, 60)}: ${cr.summary}`,
    );
  }
  return ids;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const { values } = parseArgs({ options: { readme: { type: 'boolean' } } });
  await prepare({ readme: values.readme ?? false });
}
