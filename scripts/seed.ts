/**
 * Seeds a ready-to-demo database for demo mode (COUNTERSIGN_DEMO=true): five sample
 * people without passwords, three workspaces with a realistic
 * history of change requests (merged ones, open ones that merge cleanly, and open
 * ones that conflict with later changes on Main). It can also write the sample
 * files in examples/ for the "download, edit in Excel, upload" walkthrough.
 *
 * The database is marked as the demo's for life (D9): demo mode opens nothing else, and a
 * real instance never opens it. For working on sign-in and administration with the same
 * story, `--real` makes a real instance instead: the five people are accounts with random
 * passwords, printed once (Sarah is the administrator), and the stamp key is the
 * instance's own.
 *
 *   npm run seed                          (only if no database exists yet)
 *   npm run reset                         (wipe data/ and seed again)
 *   npm run reset -- --write-examples     (and write examples/ again)
 *   npm run examples                      (only write examples/, from a demo seeded in a
 *                                          temporary folder; data/ is not touched)
 *   COUNTERSIGN_DATA=data-real npm run seed -- --real
 *
 * Every run writes the same bytes (see lib/story-clock.ts), so the version stamps
 * in the committed examples/ match any freshly seeded database. examples/ only
 * needs writing again when the seed itself changes.
 *
 *   seed-harbor-way.ts      the Harbor Way deal model and office lease
 *   seed-portfolio.ts       the Bayview portfolio model, its purchase agreement, and the Fund II budget
 */
import { randomBytes } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { applyEdits, applyParagraphEdits, parseDocx } from '../src/engine';
import { loadConfig } from '../src/server/config';
import { Db } from '../src/server/db';
import { makeDemoDatabase } from '../src/server/demo/data';
import { sampleEditDocx, sampleEditXlsx } from '../src/server/demo/sample-edits';
import { createLogger } from '../src/server/log';
import { openServices, type Services } from '../src/server/services';
import { paragraphIndex } from './lib/anchors';
import { baseConfig, buildBayview } from './lib/bayview';
import { bayview as scenarios } from './lib/scenarios';
import { seedHarborWay, type HarborWay } from './seed-harbor-way';
import { StoryClock } from './lib/story-clock';
import { seedPortfolio } from './seed-portfolio';

const force = process.argv.includes('--force');
/** Only the sample files: seed a demo in a temporary folder, write them, and delete the folder. */
const examplesOnly = process.argv.includes('--examples');
const writeExamples = examplesOnly || process.argv.includes('--write-examples');
const real = process.argv.includes('--real');
if (real && writeExamples) {
  console.error('The sample files are stamped with the demo’s key: write them from the demo seed.');
  process.exit(2);
}
/** Where the sample files go: examples/, or `--examples-dir=<folder>` (the drift test's). */
const EXAMPLES_DIR = path.resolve(
  process.cwd(),
  process.argv.find((arg) => arg.startsWith('--examples-dir='))?.split('=')[1] ?? 'examples',
);
const scratch = examplesOnly ? mkdtempSync(path.join(os.tmpdir(), 'countersign-examples-')) : null;
if (scratch) process.on('exit', () => rmSync(scratch, { recursive: true, force: true }));
// with --examples no setting from the environment applies, so every run writes the same bytes
const config = scratch ? loadConfig({ COUNTERSIGN_DATA: scratch }) : loadConfig();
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

// the demo's own database, marked before anything is in it and with the demo's public stamp key,
// so examples/ verify against any seeded demo; or, with --real, an unmarked one with its own key
const fresh = Db.open(config.databaseFile);
if (!real) makeDemoDatabase(fresh);
fresh.close();
// in this thread, so the seed's clock is the engine's too
const services = openServices({ ...config, demo: !real }, createLogger('warn'), { inline: true });
const { db } = services;

// every record and every file is stamped with the time the story says it happened, not the
// time of seeding
const clock = new StoryClock('2026-11-12T09:05:00-08:00');
clock.pin();
const at = (iso: string): void => clock.at(iso);

// id, name, title, team, initials, avatar colour; each has an address at example.com (reserved for
// examples, so no mail ever reaches anyone). In the demo they are its sample people, with no
// password: a visitor becomes one from the menu. With --real each is an account.
const PEOPLE: Array<[string, string, string, string, string, string]> = [
  ['priya', 'Priya Raman', 'Analyst', 'Acquisitions', 'PR', '#2563eb'],
  ['marcus', 'Marcus Chen', 'Associate', 'Acquisitions', 'MC', '#0d9488'],
  ['elena', 'Elena Vasquez', 'Vice President', 'Acquisitions', 'EV', '#9333ea'],
  ['david', 'David Okafor', 'General Counsel', 'Legal', 'DO', '#c2410c'],
  ['sarah', 'Sarah Whitfield', 'Managing Partner', 'Investment Committee', 'SW', '#b45309'],
];
/** The administrator of a --real database. */
const ADMIN = 'sarah';
const accounts: Array<[email: string, password: string]> = [];
for (const [id, name, title, team, initials, color] of PEOPLE) {
  const person = { id, name, title, team, initials, color };
  const email = `${id}@example.com`;
  if (real) {
    const password = randomBytes(12).toString('base64url');
    const passwordHash = await services.identity.passwords.hash(password);
    const role = id === ADMIN ? 'admin' : 'member';
    db.users.insertAccount({ ...person, email, role, passwordHash });
    accounts.push([email, password]);
  } else {
    db.users.insertSample(person);
    db.users.setEmail(id, email);
  }
}

const harborWay = await seedHarborWay(services, at);
await seedPortfolio(services.wf, at);
if (writeExamples) await writeExampleFiles(EXAMPLES_DIR, services, harborWay);
if (examplesOnly) {
  clock.release();
  await services.close();
  console.log(`Wrote the sample files to ${path.relative(process.cwd(), EXAMPLES_DIR) || '.'}/.`);
  process.exit(0);
}
await storeDiffSummaries(services);

clock.release();
const workspaces = db.workspaces.all();
const sum = (count: (workspaceId: number) => number): number =>
  workspaces.reduce((total, w) => total + count(w.id), 0);
const workspaceCount = workspaces.length;
const fileCount = sum((id) => db.files.countInWorkspace(id));
const crCount = sum((id) => db.changeRequests.inWorkspace(id).length);
const openCount = sum((id) => db.changeRequests.countOpenInWorkspace(id));
await services.close();
console.log(
  `Seeded${real ? ' a real instance' : ' the demo'}: ${PEOPLE.length} people, ${workspaceCount} workspaces, ${fileCount} files, ${crCount} change requests (${openCount} open).${writeExamples ? ' Sample files in examples/.' : ''}`,
);
if (real) {
  console.log(
    `Sign in as any of them; these passwords are shown only now (${ADMIN}@example.com is the administrator):`,
  );
  for (const [email, password] of accounts) console.log(`  ${email.padEnd(22)} ${password}`);
}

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
