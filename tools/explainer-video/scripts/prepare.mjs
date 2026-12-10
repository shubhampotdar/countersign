/**
 * Finds the seeded change requests the video uses, and adds the one example the seed does not have, in the
 * private copy of the app only (VIDEO_PORT, work/data), through the app's own API (the call its document editor
 * makes). The people are the demo's fictional users; each call carries a demo session as that person.
 *
 *  - Lease change request "Landlord comments" on the Harbor Way lease, by Marcus Chen: words deleted and inserted
 *    in one paragraph, words inserted in another, a new paragraph and a removed paragraph. Reviewer: David Okafor.
 *    (The seeded Harbor Way lease requests have no removed paragraph.)
 *
 * Writes work/prepared.json with the ids capture.mjs needs.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { BASE, WORK } from './lib/config.mjs';
import { cookieFor } from './lib/demo.mjs';

async function call(p, user, init = {}) {
  const r = await fetch(`${BASE}/api${p}`, {
    ...init,
    headers: { cookie: await cookieFor(user), ...(init.headers ?? {}) },
  });
  if (!r.ok) throw new Error(`${init.method ?? 'GET'} ${p}: ${r.status} ${await r.text()}`);
  return r.json();
}
const get = (p, user = 'marcus') => call(p, user);
const post = (p, body, user = 'marcus') =>
  call(p, user, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });

/** seeded change requests, found by title so a reseed with other ids still works */
const SEEDED = {
  refinance: 'Refinance case', // Harbor Way #4: the /cr/4/changes tour, outputs, approval, conflicts, merge
  everyKind: 'Every kind of change', // Bayview #13: all kinds in one request, filter chips, Previous / Next
  exitValue: 'Fix exit value', // Bayview #5: one formula changed (the cell comment)
  typedOver: 'Use the property manager', // Bayview #6: formulas typed over, a failing check blocks the merge
  purchaseAgreement: 'Purchase agreement: seller', // Bayview #12: a moved paragraph (GIFs)
};

export async function prepare() {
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
    message: 'Landlord comments: rent, deposit, abatement, umbrella cover',
  });
  const cr2 = await post(`/drafts/${draft2}/change-request`, {
    title: 'Landlord comments: rent, security deposit, umbrella cover',
    description:
      'Ownership asked for $53.50/SF in exchange for dropping the two months of free rent, a one-month security deposit, and umbrella liability cover in line with the other medical tenants.',
    reviewers: ['david'],
  });
  ids.leaseCr = cr2.id ?? cr2.cr?.id;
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

if (process.argv[1] === fileURLToPath(import.meta.url)) await prepare();
