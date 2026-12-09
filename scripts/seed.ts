/**
 * Seeds a ready-to-demo database: five people, three workspaces with a realistic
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
import { DATA_DIR } from '../src/server/db';
import { sampleEditDocx, sampleEditXlsx } from '../src/server/demo';
import { createServices, type Services } from '../src/server/services';
import { paragraphIndex } from './lib/anchors';
import { baseConfig, buildBayview } from './lib/bayview';
import { bayview as scenarios } from './lib/scenarios';
import { seedHarborWay, type HarborWay } from './seed-harbor-way';
import { StoryClock } from './lib/story-clock';
import { seedPortfolio } from './seed-portfolio';

const force = process.argv.includes('--force');
const writeExamples = process.argv.includes('--write-examples');
const EXAMPLES_DIR = path.resolve(process.cwd(), 'examples');
const dbFile = path.join(DATA_DIR, 'countersign.db');
if (existsSync(dbFile) && !force) {
  console.log(
    writeExamples
      ? 'Database already seeded; `npm run reset -- --write-examples` seeds it again and writes examples/.'
      : 'Database already seeded (use `npm run reset` to start over).',
  );
  process.exit(0);
}
if (force) rmSync(DATA_DIR, { recursive: true, force: true });
mkdirSync(DATA_DIR, { recursive: true });

const services = createServices();
const { db } = services;

// every record and every file is stamped with the time the story says it happened, not the
// time of seeding
const clock = new StoryClock('2026-11-12T09:05:00-08:00');
clock.pin();
db.clock = () => clock.now();
const at = (iso: string): void => clock.at(iso);

// id, name, title, team, initials, avatar colour
const PEOPLE: Array<[string, string, string, string, string, string]> = [
  ['priya', 'Priya Raman', 'Analyst', 'Acquisitions', 'PR', '#2563eb'],
  ['marcus', 'Marcus Chen', 'Associate', 'Acquisitions', 'MC', '#0d9488'],
  ['elena', 'Elena Vasquez', 'Vice President', 'Acquisitions', 'EV', '#9333ea'],
  ['david', 'David Okafor', 'General Counsel', 'Legal', 'DO', '#c2410c'],
  ['sarah', 'Sarah Whitfield', 'Managing Partner', 'Investment Committee', 'SW', '#b45309'],
];
for (const person of PEOPLE) {
  db.run(
    'INSERT INTO users (id, name, title, team, initials, color) VALUES (?,?,?,?,?,?)',
    ...person,
  );
}

const harborWay = await seedHarborWay(services, at);
await seedPortfolio(services.wf, at);
if (writeExamples) await writeExampleFiles(EXAMPLES_DIR, services, harborWay);
await storeDiffSummaries(services);

clock.release();
db.clock = () => new Date();
const count = (sql: string): number => db.get<{ n: number }>(sql)?.n ?? 0;
const workspaceCount = count('SELECT COUNT(*) AS n FROM workspaces');
const fileCount = count('SELECT COUNT(*) AS n FROM files');
const crCount = count('SELECT COUNT(*) AS n FROM change_requests');
const openCount = count("SELECT COUNT(*) AS n FROM change_requests WHERE status = 'open'");
console.log(
  `Seeded: ${PEOPLE.length} people, ${workspaceCount} workspaces, ${fileCount} files, ${crCount} change requests (${openCount} open).${writeExamples ? ' Sample files in examples/.' : ''}`,
);

/** The files a presenter downloads, edits or uploads during the demo. */
async function writeExampleFiles(
  dir: string,
  { wf, storage }: Services,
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
  const mainModel = await wf.stampedDownload(wf.file(modelId).main_version_id, 'marcus');
  const mainLease = await wf.stampedDownload(wf.file(leaseId).main_version_id, 'david');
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
  const beforeLender = await storage.get(wf.version(modelBeforeLender).blob);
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
  const changeRequests = database.all<{ base_version_id: number; head_version_id: number }>(
    'SELECT d.base_version_id, d.head_version_id FROM change_requests cr JOIN drafts d ON d.id = cr.draft_id',
  );
  for (const draft of changeRequests) {
    await wf.diffSummary(draft.base_version_id, draft.head_version_id);
  }
  for (const file of database.all<{ id: number }>('SELECT id FROM files')) {
    const mainVersions = database.all<{ id: number }>(
      'SELECT id FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number',
      file.id,
    );
    for (let i = 1; i < mainVersions.length; i++) {
      await wf.diffSummary(mainVersions[i - 1].id, mainVersions[i].id);
    }
  }
}
