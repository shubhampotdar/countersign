/**
 * Adds the examples the seed does not have, in the private instance only (port 4320, work/data), through the
 * app's own API, the same calls its in-browser editors make:
 *
 *  - Workbook change request "Q1 reforecast" by Marcus Chen: one input change (rent growth), a formula change
 *    (management fee now on gross potential rent), a deleted row (a tenant moves out) and an inserted row
 *    (a new tenant). Recalculated cells follow by themselves. Reviewer: Elena Vasquez.
 *  - Lease change request "Landlord comments" by Marcus Chen: words deleted and inserted in one paragraph, words
 *    inserted in another, a new paragraph and a removed paragraph. Reviewer: David Okafor.
 *
 * Writes work/prepared.json with the ids the capture script needs.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { BASE, WORK } from './app.mjs';

async function call(p, user, init = {}) {
  const r = await fetch(`${BASE}/api${p}`, { ...init, headers: { 'x-user-id': user, ...(init.headers ?? {}) } });
  if (!r.ok) throw new Error(`${init.method ?? 'GET'} ${p}: ${r.status} ${await r.text()}`);
  return r.json();
}
const get = (p, user = 'marcus') => call(p, user);
const post = (p, body, user = 'marcus') =>
  call(p, user, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) });

const serial = (iso) => Math.round((Date.parse(`${iso}T00:00:00Z`) - Date.parse('1899-12-30T00:00:00Z')) / 86400000);

/** Copy the style index of every cell in row `from` onto row `row` of a sheet, then upload as a new draft version. */
async function uploadFormattedRow(draftId, sheetName, row, from) {
  const { createRequire } = await import('node:module');
  const require = createRequire(path.join(WORK, 'app', 'package.json'));
  const JSZip = require('jszip');
  const dj = await get(`/drafts/${draftId}`);
  const r = await fetch(`${BASE}/api/versions/${dj.head.id}/download?raw=1`, { headers: { 'x-user-id': 'marcus' } });
  const zip = await JSZip.loadAsync(Buffer.from(await r.arrayBuffer()));
  const wb = await zip.file('xl/workbook.xml').async('string');
  const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const rid = new RegExp(`<sheet[^>]*name="${sheetName}"[^>]*r:id="([^"]+)"`).exec(wb)[1];
  const target = new RegExp(`<Relationship[^>]*Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)?.[1]
    ?? new RegExp(`<Relationship[^>]*Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels)[1];
  const sheetPath = `xl/${target.replace(/^\/?xl\//, '')}`;
  let xml = await zip.file(sheetPath).async('string');
  const styles = {};
  for (const m of xml.matchAll(new RegExp(`<c r="([A-Z]+)${from}"([^>]*)>`, 'g'))) styles[m[1]] = /\ss="(\d+)"/.exec(m[2])?.[1];
  xml = xml.replace(new RegExp(`<c r="([A-Z]+)${row}"([^>]*?)(/?)>`, 'g'), (all, col, attrs, slash) => {
    const s = styles[col];
    if (!s) return all;
    const a = /\ss="\d+"/.test(attrs) ? attrs.replace(/\ss="\d+"/, ` s="${s}"`) : `${attrs} s="${s}"`;
    return `<c r="${col}${row}"${a}${slash}>`;
  });
  // the suite number is text in the other rows ("400"); the editor stored it as a number
  xml = xml.replace(new RegExp(`<c r="B${row}"([^>]*?)>\\s*<v>(\\d+)</v>\\s*</c>`), (all, attrs, v) =>
    `<c r="B${row}"${attrs.replace(/\st="[^"]*"/, '')} t="inlineStr"><is><t>${v}</t></is></c>`);
  zip.file(sheetPath, xml);
  const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const form = new FormData();
  form.append('file', new Blob([out]), 'Harbor Way Acquisition Model.xlsx');
  form.append('message', 'Formatted the new Tidewater row like the other tenants');
  const up = await fetch(`${BASE}/api/drafts/${draftId}/versions`, { method: 'POST', headers: { 'x-user-id': 'marcus' }, body: form });
  if (!up.ok) throw new Error(`upload: ${up.status} ${await up.text()}`);
}

export async function prepare() {
  const ws = await get('/workspaces/1');
  const model = ws.files.find((f) => f.name.endsWith('.xlsx'));
  const lease = ws.files.find((f) => f.name.endsWith('.docx'));

  // ------------------------------------------------------------ workbook: all five kinds in one request
  const d1 = await post(`/files/${model.id}/drafts`, { name: 'Q1 reforecast' });
  const draft1 = d1.draft?.id ?? d1.id;
  // Rent Roll today: rows 4-9 tenants (row 7 Bayside Physical Therapy), row 10 total.
  // Structural edits run first, in order: delete row 7 (Pinecrest -> 7, Lumen -> 8, total -> 9),
  // then insert a row at 8 (inside the SUM range, so the totals grow to include it). Cell edits address the result.
  const edits = [
    { kind: 'deleteRow', sheet: 'Rent Roll', row: 7 },
    { kind: 'insertRow', sheet: 'Rent Roll', row: 8 },
    { kind: 'set', sheet: 'Rent Roll', addr: 'A8', input: 'Tidewater Insurance Agency' },
    { kind: 'set', sheet: 'Rent Roll', addr: 'B8', input: '430' },
    { kind: 'set', sheet: 'Rent Roll', addr: 'C8', input: '5400' },
    { kind: 'set', sheet: 'Rent Roll', addr: 'D8', input: String(serial('2027-03-01')) },
    { kind: 'set', sheet: 'Rent Roll', addr: 'E8', input: String(serial('2034-02-28')) },
    { kind: 'set', sheet: 'Rent Roll', addr: 'F8', input: '46.5' },
    { kind: 'set', sheet: 'Rent Roll', addr: 'G8', input: '=C8*F8' },
    { kind: 'set', sheet: 'Rent Roll', addr: 'H8', input: '=G8/$G$10' },
    { kind: 'set', sheet: 'Assumptions', addr: 'B18', input: '3.5%' },
    ...['B', 'C', 'D', 'E', 'F'].map((c) => ({ kind: 'set', sheet: 'Cash Flow', addr: `${c}11`, input: `=-${c}6*Assumptions!$B$22` })),
  ];
  await post(`/drafts/${draft1}/edits`, { edits, message: 'Q1 reforecast: Bayside out, Tidewater in, rent growth 3.5%, fee on gross rent' });
  // The in-browser editor gives an inserted row no number formats (dates show as serial numbers). Do what a
  // person would do in Excel: format the new row like its neighbour, and upload that as the next draft version.
  await uploadFormattedRow(draft1, 'Rent Roll', 8, 7);
  const cr1 = await post(`/drafts/${draft1}/change-request`, {
    title: 'Q1 reforecast: Tidewater lease, Bayside move-out, fee basis',
    description: 'Bayside Physical Therapy gave notice; Tidewater Insurance signed for the same 5,400 SF in Suite 430. ' +
      'Rent growth to 3.5% per the broker survey, and the management fee now follows the new contract: 3% of gross potential rent.',
    reviewers: ['elena'],
  });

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
  const rep = (i, a, b) => { if (!blocks[i].includes(a)) throw new Error(`"${a}" not in paragraph ${i}`); return blocks[i].replace(a, b); };
  const docEdits = [
    { index: rent, text: rep(rent, '$52.00', '$53.50') },
    { index: rent, op: 'insertAfter', text: 'Security deposit. On signing, Tenant shall deposit $9,600 with Landlord as security for its obligations under this Lease, to be returned within thirty (30) days after the end of the Term, less any amounts applied to cure a default.' },
    { index: abatement, op: 'delete', text: '' },
    { index: insurance, text: rep(insurance, '$2,000,000 per occurrence', '$2,000,000 per occurrence, umbrella liability insurance of not less than $5,000,000') },
  ];
  await post(`/drafts/${draft2}/doc-edits`, { blocks: docEdits, message: 'Landlord comments: rent, deposit, abatement, umbrella cover' });
  const cr2 = await post(`/drafts/${draft2}/change-request`, {
    title: 'Landlord comments: rent, security deposit, umbrella cover',
    description: 'Ownership asked for $53.50/SF in exchange for dropping the two months of free rent, a one-month security deposit, and umbrella liability cover in line with the other medical tenants.',
    reviewers: ['david'],
  });
  const ids = { modelFile: model.id, leaseFile: lease.id, reforecastCr: cr1.id ?? cr1.cr?.id, leaseCr: cr2.id ?? cr2.cr?.id, draft1, draft2 };
  writeFileSync(path.join(WORK, 'prepared.json'), JSON.stringify(ids, null, 2));
  console.log('prepared', ids);
  for (const id of [ids.reforecastCr, ids.leaseCr]) {
    const cr = await get(`/change-requests/${id}`, 'elena');
    console.log(`  #${cr.cr.number} ${cr.cr.title}: ${cr.summary}`);
  }
  return ids;
}

if (process.argv[1]?.endsWith('prepare.mjs')) await prepare();
