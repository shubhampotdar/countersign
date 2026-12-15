/**
 * What the engine could not compare or recalculate travels with the work:
 * the upload answer, each version, the diff, the merge preview, the stored
 * merge record and the evidence pack. Evidence without them would overstate
 * what was reviewed.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { buildEvidence } from '../../src/server/evidence';
import { versionView } from '../../src/server/api/views';
import { noticesFor } from '../../src/server/notify/notifications';
import { BUILT_IN_RUNNER } from '../../src/server/workflow/checks';
import type { WorkflowEvent } from '../../src/server/workflow/records';
import JSZip from 'jszip';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let s: TestServices;
let wsId = 0;

beforeEach(() => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  wsId = s.wf.createWorkspace('T', '', { members: { ana: 'owner', vp: 'reviewer' } }).id;
});
afterEach(() => s.close());

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** A document whose body is `body`. */
async function docOf(body: string): Promise<Buffer> {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

const BOXED = `<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:pict><w:txbxContent>${p('Boxed words')}</w:txbxContent></w:pict></w:r></w:p>`;

/** Through a change request to its merge, returning everything that should carry the notice. */
async function throughMerge(fileId: number, edit: (draftId: number) => Promise<unknown>) {
  const draft = s.wf.startDraft(fileId, 'edit', 'ana');
  await edit(draft.id);
  const head = s.wf.draft(draft.id).headVersionId;
  const diff = await s.wf.compareVersions(s.wf.draft(draft.id).baseVersionId, head);
  const cr = await s.wf.openChangeRequest(draft.id, 'edit', '', ['vp'], 'ana');
  s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId);
  await s.wf.merge(cr.id, {}, 'ana');
  return {
    version: versionView(s.wf.version(head)),
    diff: JSON.parse(Buffer.from(diff.json).toString('utf8')),
    record: JSON.parse(s.db.merges.latest(cr.id)?.notices ?? '[]'),
    checks: s.wf.latestChecks(cr.id, head),
    evidence: await buildEvidence(s.wf, cr.id, 'ana'),
  };
}

it('carries text a document holds that is not compared, from upload to evidence', async () => {
  const doc = await docOf(p('Intro') + BOXED + p('End'));
  const file = await s.wf.addFile(wsId, 'Boxed.docx', doc, 'ana');
  const notice = expect.stringMatching(/text boxes is not compared.*Boxed words/);
  expect(file.notices).toEqual([notice]);
  expect(versionView(s.wf.version(s.wf.file(file.id).mainVersionId ?? 0)).notices).toEqual([
    notice,
  ]);
  const found = await throughMerge(file.id, (id) =>
    s.wf.editDocDraft(id, [{ index: 0, text: 'Intro, reworded' }], 'edit', 'ana'),
  );
  expect(found.version.notices).toEqual([notice]);
  expect(found.diff.notices).toEqual([notice]);
  expect(found.evidence.whatChanged.notices).toEqual([notice]);
  expect(found.evidence.merge?.notices).toEqual(expect.arrayContaining([notice]));
  expect(found.record).toEqual(expect.arrayContaining([notice]));
});

/** The engine's sentence on a document that arrived with tracked changes. */
const isTracked = (n: string) => /tracked changes \(1 insertion and 1 deletion, by .*Lee/.test(n);

it('says once that a document arrived with tracked changes, from upload to evidence', async () => {
  const tracked =
    p('Intro') +
    '<w:p><w:ins w:id="1" w:author="Lee"><w:r><w:t>Added by Lee</w:t></w:r></w:ins></w:p>' +
    '<w:p><w:del w:id="2" w:author="Kim"><w:r><w:delText>Cut by Kim</w:delText></w:r></w:del></w:p>';
  const file = await s.wf.addFile(wsId, 'Tracked.docx', await docOf(tracked), 'ana');
  // the engine puts it in DocModel.notices; the server must not add it a second time
  expect(file.notices.filter(isTracked)).toHaveLength(1);
  const found = await throughMerge(file.id, (id) =>
    s.wf.editDocDraft(id, [{ index: 0, text: 'Intro, reworded' }], 'edit', 'ana'),
  );
  expect(found.version.notices.filter(isTracked)).toHaveLength(1);
  expect(found.evidence.whatChanged.notices.filter(isTracked)).toHaveLength(1);
  for (const list of [found.diff.notices ?? [], found.record, found.evidence.merge?.notices ?? []])
    expect((list as string[]).filter(isTracked).length).toBeLessThanOrEqual(1);
});

it('carries formulas that could not be recalculated, naming the cells in the evidence', async () => {
  const book = await makeXlsx({ S: [[5, '=INDIRECT("A1")*2']] });
  const file = await s.wf.addFile(wsId, 'Book.xlsx', book, 'ana');
  // the checks that read values cannot run on it, and have not passed: an owner lets it through
  s.wf.updateWorkspaceSettings(wsId, { requireChecks: false });
  const found = await throughMerge(file.id, (id) =>
    s.wf.editDraft(id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '6' }], 'edit', 'ana'),
  );
  s.wf.updateWorkspaceSettings(wsId, { requireChecks: true });
  expect(found.checks.filter((c) => c.status === 'not-run').map((c) => c.name)).toEqual([
    'No new formula errors',
    'Balance checks equal zero',
  ]);
  const notice = expect.stringMatching(/may be out of date.*S!B1/);
  expect(found.version.notices).toEqual([notice]);
  expect(found.evidence.whatChanged.notices).toEqual([notice]);
  expect(found.evidence.merge?.notices).toEqual([notice]);
  // the file read back does not know them; the writer said which, and the version kept it
  expect(found.evidence.whatChanged.notRecalculated).toEqual(['S!B1']);
  expect(JSON.parse(s.wf.version(found.version.id).notRecalculated ?? '[]')).toEqual(['S!B1']);
});

const event = (data: Record<string, number>) => ({
  type: 'cr.checks',
  actor: null,
  scope: { workspace: wsId, file: 1, cr: 1 },
  data: { versionId: 2, passed: 0, failed: 0, notRun: 0, total: 3, ...data },
});

async function opened() {
  const file = await s.wf.addFile(wsId, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'ana');
  const draft = s.wf.startDraft(file.id, 'edit', 'ana');
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }], 'e', 'ana');
  return s.wf.openChangeRequest(draft.id, 'edit', '', ['vp'], 'ana');
}

describe('checks that failed or did not run', () => {
  it('tell the author, counting the checks not run as not passed', async () => {
    await opened();
    expect(noticesFor(s.db, event({ notRun: 2, passed: 1 }) as WorkflowEvent)).toEqual([
      expect.objectContaining({
        userId: 'ana',
        type: 'checks',
        text: expect.stringMatching(/2 checks did not run/),
      }),
    ]);
    expect(noticesFor(s.db, event({ failed: 1, notRun: 1 }) as WorkflowEvent)).toEqual([
      expect.objectContaining({ text: expect.stringMatching(/1 check failed and 1 did not run/) }),
    ]);
  });

  it('say nothing when every check passed', async () => {
    await opened();
    expect(noticesFor(s.db, event({ passed: 3 }) as WorkflowEvent)).toEqual([]);
  });
});

it('blocks a merge on a built-in check that fails after the change request opened', async () => {
  // as xlsx.nothing-lost will, at merge preview time: a later run on the same version
  const file = await s.wf.addFile(wsId, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'ana');
  const draft = s.wf.startDraft(file.id, 'edit', 'ana');
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }], 'e', 'ana');
  const cr = await s.wf.openChangeRequest(draft.id, 'edit', '', ['vp'], 'ana');
  s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId);
  expect((await s.wf.allBlockers(cr.id)).blockers).toEqual([]);
  const head = s.wf.draft(draft.id).headVersionId;
  const run = s.db.checkRuns.start({
    crId: cr.id,
    versionId: head,
    key: 'xlsx.nothing-lost',
    name: 'Nothing lost',
    runner: BUILT_IN_RUNNER,
  });
  s.db.checkRuns.finish(run, {
    status: 'failed',
    summary: 'Writing the merge would drop a pivot table.',
    findings: [],
  });
  expect((await s.wf.allBlockers(cr.id)).blockers).toEqual([
    expect.stringMatching(/check failed: Nothing lost/),
  ]);
  const main = s.wf.file(file.id).mainVersionId;
  await expect(s.wf.merge(cr.id, {}, 'ana')).rejects.toMatchObject({ status: 409 });
  expect(s.wf.file(file.id).mainVersionId).toBe(main);
});
