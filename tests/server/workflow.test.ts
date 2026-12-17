import { beforeEach, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import type { Workflow } from '../../src/server/workflow';
import { must } from '../../src/engine/common/must';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { applyEdits } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, PATIENT_TEST_MS } from './harness';

const SPEC = {
  Assumptions: [
    ['Assumption', 'Value'],
    ['Rent growth', 0.03],
    ['Vacancy', 0.07],
    ['Interest rate', 0.065],
  ],
  'Rent Roll': [
    ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
    ['Acme Corp', 10000, 30, '=B2*C2'],
    ['Northwind', 8000, 28, '=B3*C3'],
    ['Globex', 6000, 32, '=B4*C4'],
    ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
    ['Yield', null, null, '=D5*(1-Assumptions!B3)/10000000'],
  ],
};

let wf: Workflow;
async function setup() {
  const services = openTestServices();
  const w = services.wf;
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
    ['pt', 'Pat', 'Partner'],
  ]);
  const ws = w.createWorkspace('Test', '', { members: { ana: 'owner', vp: 'owner', pt: 'owner' } });
  const buf = await makeXlsx(SPEC, { 'Rent Roll!D6': '0.00%', 'Assumptions!B4': '0.00%' });
  const f = await w.addFile(ws.id, 'Model.xlsx', buf, 'ana');
  return { w, ws, f };
}

async function mergeEdit(
  w: Workflow,
  fileId: number,
  edits: Parameters<typeof applyEdits>[1],
  title: string,
  opts: { approver?: string } = {},
) {
  const d = w.startDraft(fileId, title, 'ana');
  const head = await w.blobs.get(w.version(d.headVersionId).blob);
  await w.addDraftVersion(
    d.id,
    await applyEdits(head, edits),
    title,
    'ana',
    'upload',
    'Model.xlsx',
  );
  const cr = await w.openChangeRequest(d.id, title, '', ['vp'], 'ana');
  await w.review(
    cr.id,
    'approved',
    '',
    opts.approver ?? 'vp',
    w.draft(w.cr(cr.id).draftId).headVersionId,
  );
  return { cr, version: await w.merge(cr.id, {}, opts.approver ?? 'vp') };
}

describe('locked versions and what changed since', () => {
  let ctx: Awaited<ReturnType<typeof setup>>;
  beforeEach(async () => {
    ctx = await setup();
    wf = ctx.w;
  }, PATIENT_TEST_MS);

  it('locks a Main version under a permanent name', async () => {
    const v1 = wf.file(ctx.f.id).mainVersionId;
    const locked = wf.lockVersion(v1, 'IC version', 'vp');
    expect(locked).toMatchObject({ locked: true, tag: 'IC version', lockedBy: 'vp' });
    expect(() => wf.tagVersion(v1, 'something else', 'vp')).toThrow(/locked/);
    expect(() => wf.lockVersion(v1, 'again', 'vp')).toThrow(/already locked/);
  });

  it('compares a locked version with current Main, with output impact and the requests merged since', async () => {
    const v1 = wf.file(ctx.f.id).mainVersionId;
    wf.lockVersion(v1, 'IC version', 'vp');
    await wf.addKeyOutput(ctx.f.id, { label: 'Yield', sheet: 'Rent Roll', r: 6, c: 4 }, 'ana');
    await mergeEdit(
      wf,
      ctx.f.id,
      [{ kind: 'set', sheet: 'Assumptions', addr: 'B3', input: '5%' }],
      'Vacancy to 5%',
    );
    await mergeEdit(
      wf,
      ctx.f.id,
      [
        { kind: 'insertRow', sheet: 'Rent Roll', row: 4 },
        { kind: 'set', sheet: 'Rent Roll', addr: 'A4', input: 'Hooli' },
        { kind: 'set', sheet: 'Rent Roll', addr: 'B4', input: '1000' },
        { kind: 'set', sheet: 'Rent Roll', addr: 'C4', input: '50' },
        { kind: 'set', sheet: 'Rent Roll', addr: 'D4', input: '=B4*C4' },
      ],
      'Add Hooli',
    );
    const s = await wf.changesSince(ctx.f.id, v1);
    expect(s.crs.map((c) => c.title)).toEqual(['Vacancy to 5%', 'Add Hooli']);
    expect(JSON.parse(new TextDecoder().decode(s.diff)).summary).toMatch(/1 input.*1 row inserted/);
    // the key output followed its cell from row 6 to row 7
    const yieldRow = must(s.impact, 'impact on the key output').rows[0];
    expect(yieldRow).toMatchObject({
      label: 'Yield',
      before: { addr: 'D6' },
      after: { addr: 'D7' },
      kind: 'percent',
    });
    // vacancy 7% -> 5% and +$50k rent: (766,000 * 0.95) / 1e7 vs (716,000 * 0.93) / 1e7 = +61.8 bps
    expect(yieldRow.bps).toBe(62);
  });

  it('records a verified merge and blocks a big output move until the named approver signs off', async () => {
    await wf.addKeyOutput(ctx.f.id, { label: 'Yield', sheet: 'Rent Roll', r: 6, c: 4 }, 'ana');
    wf.updateWorkspaceSettings(ctx.ws.id, { impactBps: 1, impactApprover: 'pt' });
    const d = wf.startDraft(ctx.f.id, 'Big move', 'ana');
    const head = await wf.blobs.get(wf.version(d.headVersionId).blob);
    await wf.addDraftVersion(
      d.id,
      await applyEdits(head, [{ kind: 'set', sheet: 'Rent Roll', addr: 'C2', input: '60' }]),
      'x',
      'ana',
      'upload',
      'Model.xlsx',
    );
    const cr = await wf.openChangeRequest(d.id, 'Big move', '', ['vp'], 'ana');
    await wf.review(cr.id, 'approved', '', 'vp', wf.draft(wf.cr(cr.id).draftId).headVersionId);
    const b = await wf.allBlockers(cr.id);
    expect(b.blockers.join(' ')).toMatch(
      /Yield \+\d+ bps moves more than 1 bps, so Pat \(Partner\) must approve/,
    );
    await expect(wf.merge(cr.id, {}, 'vp')).rejects.toThrow(/Pat/);
    await wf.review(cr.id, 'approved', '', 'pt', wf.draft(wf.cr(cr.id).draftId).headVersionId);
    const v = await wf.merge(cr.id, {}, 'vp');
    const rec = wf.db.merges.succeeded(cr.id);
    expect(JSON.parse(rec?.selfCheck ?? 'null')).toMatchObject({ ok: true });
    expect(wf.db.events.ofChangeRequest(cr.id).some((e) => e.type === 'cr.merge_verified')).toBe(
      true,
    );
    expect(v.blob).toBe(wf.version(wf.draft(d.id).headVersionId).blob); // Main had not moved: the reviewed bytes became Main
    const review = wf.db.reviews.ofChangeRequest(cr.id).find((r) => r.userId === 'pt');
    expect(review?.versionSha).toBe(v.blob);
  });
});

describe('version stamps and returned copies', () => {
  let ctx: Awaited<ReturnType<typeof setup>>;
  beforeEach(async () => {
    ctx = await setup();
    wf = ctx.w;
  }, PATIENT_TEST_MS);

  it('stamps a copy with the version it came from, touching only the custom properties', async () => {
    const vid = wf.file(ctx.f.id).mainVersionId;
    const stored = await wf.blobs.get(wf.version(vid).blob);
    const out = await wf.stampedDownload(vid, 'vp');
    const secret = wf.db.instanceKeys.get('stamp-hmac');
    const reading = must(await readStamp(out, { secret }), 'stamp of the download');
    expect(reading.verified).toBe(true);
    const s = reading.stamp;
    expect(s).toMatchObject({
      versionId: vid,
      fileId: ctx.f.id,
      fileName: 'Model.xlsx',
      label: 'Main version 1',
      sha256: wf.version(vid).blob,
      downloadedBy: 'Vera',
    });
    const [a, b] = await Promise.all([JSZip.loadAsync(stored), JSZip.loadAsync(out)]);
    for (const name of Object.keys(a.files)) {
      if (
        a.files[name].dir ||
        ['[Content_Types].xml', '_rels/.rels', 'docProps/custom.xml'].includes(name)
      )
        continue;
      expect(
        (await must(b.file(name), name).async('nodebuffer')).equals(
          await must(a.file(name), name).async('nodebuffer'),
        ),
        name,
      ).toBe(true);
    }
    // re-stamping replaces the old stamp instead of piling up
    const again = await stampPackage(out, { ...s, versionId: 99, label: 'x' }, { secret });
    expect(
      must(await readStamp(again, { secret }), 'stamp after re-stamping').stamp.versionId,
    ).toBe(99);
    const customPart = (await JSZip.loadAsync(again)).file('docProps/custom.xml');
    const custom = await must(customPart, 'docProps/custom.xml').async('string');
    expect((custom.match(/CountersignVersionId/g) ?? []).length).toBe(1);
  });

  it('places a stamped copy that came back exactly, and opens it as a draft against what was sent', async () => {
    const v1 = wf.file(ctx.f.id).mainVersionId;
    const sent = await wf.stampedDownload(v1, 'vp');
    // Main moves on after the copy was sent
    await mergeEdit(
      wf,
      ctx.f.id,
      [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' }],
      'Rate',
    );
    // the copy comes back with the other side's edits (stamp survives editing)
    const back = await applyEdits(sent, [
      { kind: 'set', sheet: 'Rent Roll', addr: 'C3', input: '29' },
    ]);
    const placed = await wf.placeCopy(ctx.f.id, back, 'Model - their comments.xlsx', 'ana');
    expect(placed).toMatchObject({
      how: 'stamp',
      version: { id: v1, number: 1 },
      isCurrentMain: false,
      suggestion: 'new-draft',
    });
    expect(placed.summary).toMatch(/^\d+ cells changed on 1 sheet: 1 input/);
    const { draft } = await wf.draftFromCopy(
      ctx.f.id,
      placed.token,
      v1,
      '',
      '',
      'Model - their comments.xlsx',
      'ana',
    );
    expect(draft.baseVersionId).toBe(v1);
    const cr = await wf.openChangeRequest(draft.id, 'Their comments', '', ['vp'], 'ana');
    const m = await wf.computeMerge(cr.id);
    expect(m.mainMoved).toBe(true);
    expect(m.conflicts).toEqual([]);
  });

  it('falls back to the closest version by content for an unstamped copy, and says it is a guess', async () => {
    const v1 = wf.file(ctx.f.id).mainVersionId;
    const raw1 = await wf.blobs.get(wf.version(v1).blob);
    await mergeEdit(
      wf,
      ctx.f.id,
      [
        { kind: 'insertRow', sheet: 'Rent Roll', row: 2 },
        { kind: 'set', sheet: 'Rent Roll', addr: 'A2', input: 'Umbrella' },
      ],
      'Umbrella',
    );
    const back = await applyEdits(raw1, [
      { kind: 'set', sheet: 'Assumptions', addr: 'B2', input: '2.5%' },
    ]);
    const placed = await wf.placeCopy(ctx.f.id, back, 'old copy.xlsx', 'ana');
    expect(placed.how).toBe('guess');
    expect(placed.version.id).toBe(v1);
    expect(placed.similarity).toBeGreaterThan(0.8);
  });
});
