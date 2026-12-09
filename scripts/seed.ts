/**
 * Seeds a ready-to-demo database for demo mode (COUNTERSIGN_DEMO=true): five sample
 * people without passwords, three workspaces with a realistic
 * history of change requests (merged ones, open ones that merge cleanly, and open
 * ones that conflict with later changes on Main). It can also write the sample
 * files in examples/ for the "download, edit in Excel, upload" walkthrough.
 *
 *   npm run seed                          (only if no database exists yet)
 *   npm run reset                         (wipe data/ and seed again)
 *   npm run reset -- --write-examples     (and write examples/ again)
 *
 * Every run writes the same bytes (see lib/story-clock.ts), so the version stamps
 * in the committed examples/ match any freshly seeded database. examples/ only
 * needs writing again when the seed itself changes.
 *
 *   seed-harbor-way.ts      the Harbor Way deal model and office lease
 *   seed-portfolio.ts       the Bayview portfolio model, its purchase agreement, and the Fund II budget
 */
import { existsSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { applyEdits, applyParagraphEdits, parseDocx } from '../src/engine';
import { loadConfig } from '../src/server/config';
import { sampleEditDocx, sampleEditXlsx } from '../src/server/demo/sample-edits';
import { createLogger } from '../src/server/log';
import { openServices, type Services } from '../src/server/services';
import { paragraphIndex } from './lib/anchors';
import { baseConfig, buildBayview } from './lib/bayview';
import { bayview as scenarios } from './lib/scenarios';
import { seedHarborWay, type HarborWay } from './seed-harbor-way';
import { StoryClock } from './lib/story-clock';
import { seedPortfolio } from './seed-portfolio';

/** Not a secret: the demo's data is public, and so is the key its sample files are stamped with. */
const DEMO_STAMP_KEY = 'Y291bnRlcnNpZ24gZGVtbyBzdGFtcHMsIG5vdCBhIHNlY3JldA==';

const force = process.argv.includes('--force');
const writeExamples = process.argv.includes('--write-examples');
const EXAMPLES_DIR = path.resolve(process.cwd(), 'examples');
const config = loadConfig();
if (existsSync(config.databaseFile) && !force) {
  console.log(
    writeExamples
      ? 'Database already seeded; `npm run reset -- --write-examples` seeds it again and writes examples/.'
      : 'Database already seeded (use `npm run reset` to start over).',
  );
  process.exit(0);
}
if (force) rmSync(config.dataDir, { recursive: true, force: true });
mkdirSync(config.dataDir, { recursive: true });

const services = openServices(config, createLogger('warn'));
const { db } = services;
// the demo's stamp key is public and fixed, so examples/ verify against any seeded database
db.instanceKeys.preset('stamp-hmac', DEMO_STAMP_KEY);

// every record and every file is stamped with the time the story says it happened, not the
// time of seeding
const clock = new StoryClock('2026-11-12T09:05:00-08:00');
clock.pin();
const at = (iso: string): void => clock.at(iso);

// id, name, title, team, initials, avatar colour; each has an address at example.com (reserved for
// examples, so no mail ever reaches anyone) and no password: in demo mode a visitor becomes one of
// them from the menu, and `countersign user reset-password` gives one a password outside it
const PEOPLE: Array<[string, string, string, string, string, string]> = [
  ['priya', 'Priya Raman', 'Analyst', 'Acquisitions', 'PR', '#2563eb'],
  ['marcus', 'Marcus Chen', 'Associate', 'Acquisitions', 'MC', '#0d9488'],
  ['elena', 'Elena Vasquez', 'Vice President', 'Acquisitions', 'EV', '#9333ea'],
  ['david', 'David Okafor', 'General Counsel', 'Legal', 'DO', '#c2410c'],
  ['sarah', 'Sarah Whitfield', 'Managing Partner', 'Investment Committee', 'SW', '#b45309'],
];
for (const [id, name, title, team, initials, color] of PEOPLE) {
  db.users.insert({ id, name, title, team, initials, color });
  db.users.setEmail(id, `${id}@example.com`);
}

const harborWay = await seedHarborWay(services, at);
await seedPortfolio(services.wf, at);
if (writeExamples) await writeExampleFiles(EXAMPLES_DIR, services, harborWay);
await storeDiffSummaries(services);

clock.release();
const workspaces = db.workspaces.all();
const sum = (count: (workspaceId: number) => number): number =>
  workspaces.reduce((total, w) => total + count(w.id), 0);
const workspaceCount = workspaces.length;
const fileCount = sum((id) => db.files.countInWorkspace(id));
const crCount = sum((id) => db.changeRequests.inWorkspace(id).length);
const openCount = sum((id) => db.changeRequests.countOpenInWorkspace(id));
db.close();
console.log(
  `Seeded: ${PEOPLE.length} people, ${workspaceCount} workspaces, ${fileCount} files, ${crCount} change requests (${openCount} open).${writeExamples ? ' Sample files in examples/.' : ''}`,
);

/** The files a presenter downloads, edits or uploads during the demo. */
async function writeExampleFiles(
  dir: string,
  { wf, blobs }: Services,
  { modelId, leaseId, leaseAsSent, modelBeforeLender }: HarborWay,
): Promise<void> {
  mkdirSync(dir, { recursive: true });
  const write = (name: string, contents: Buffer): void =>
    writeFileSync(path.join(dir, name), contents);

  // two large workbooks for the "compare two files" page
  const icMemo = baseConfig();
  const icRefresh = scenarios.everything(
    scenarios.floating(scenarios.tidy(scenarios.estoppels(icMemo))),
  );
  write('Bayview Portfolio Model - IC memo.xlsx', await buildBayview(icMemo));
  write('Bayview Portfolio Model - IC refresh.xlsx', await buildBayview(icRefresh));

  at('2026-11-24T10:00:00-08:00');
  // the copies Marcus and David downloaded, each with its version stamp
  const mainModel = await wf.stampedDownload(wf.file(modelId).mainVersionId, 'marcus');
  const mainLease = await wf.stampedDownload(wf.file(leaseId).mainVersionId, 'david');
  write('Harbor Way Model - as sent.xlsx', mainModel);
  write('Harbor Way Model - edited.xlsx', await sampleEditXlsx(mainModel));
  write(
    'Harbor Way Model - with a mistake.xlsx',
    await sampleEditXlsx(mainModel, { mistake: true }),
  );
  write('Office Lease - edited.docx', await sampleEditDocx(mainLease));

  // what came back from the tenant's counsel: the stamped "Sent to tenant" copy, edited in Word
  write('Office Lease - as sent to tenant.docx', leaseAsSent);
  const paragraphs = (await parseDocx(leaseAsSent)).blocks.map((block) => block.text);
  const allowance = paragraphIndex(
    paragraphs,
    'Landlord shall provide a tenant improvement allowance',
  );
  const abatement = paragraphIndex(paragraphs, 'Base rent for the first two (2) months');
  const tenantComments = await applyParagraphEdits(leaseAsSent, [
    {
      index: allowance,
      text: paragraphs[allowance]
        .replace('$55.00 per rentable square foot', '$65.00 per rentable square foot')
        .replace('twelve (12) months', 'eighteen (18) months'),
    },
    {
      index: abatement,
      text: paragraphs[abatement].replace('first two (2) months', 'first three (3) months'),
    },
  ]);
  write('Office Lease - tenant comments.docx', tenantComments);

  // what came back from the lender: a copy that went out before stamping, so it has no stamp
  const beforeLender = await blobs.get(wf.version(modelBeforeLender).blob);
  const lenderEdits = await applyEdits(beforeLender, [
    { kind: 'set', sheet: 'Assumptions', addr: 'B11', input: '55%' },
    { kind: 'set', sheet: 'Assumptions', addr: 'B14', input: '25' },
  ]);
  write('Harbor Way Model - from lender.xlsx', lenderEdits);
}

/**
 * Stores what each change request and each step of Main contains, so the lists and the
 * "each kind of change" index load instantly.
 */
async function storeDiffSummaries({ db: database, wf }: Services): Promise<void> {
  for (const workspace of database.workspaces.all()) {
    for (const cr of database.changeRequests.inWorkspace(workspace.id)) {
      const draft = wf.draft(cr.draftId);
      await wf.diffSummary(draft.baseVersionId, draft.headVersionId);
    }
    for (const file of database.files.inWorkspace(workspace.id)) {
      const mainVersions = database.versions.mainOf(file.id);
      mainVersions.sort((a, b) => a.number - b.number);
      for (let i = 1; i < mainVersions.length; i++) {
        await wf.diffSummary(mainVersions[i - 1].id, mainVersions[i].id);
      }
    }
  }
}
