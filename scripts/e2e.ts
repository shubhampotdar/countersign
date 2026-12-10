/**
 * End-to-end run in a real browser (your installed Google Chrome, driven by
 * puppeteer-core). Seeds a separate copy of the demo data, starts the app on
 * port 4310, clicks through the whole workflow, saves screenshots to
 * test-results/e2e-4310/screenshots/, and checks the merged files by re-opening
 * them.
 *
 *   npm run e2e
 *   E2E_PORT=4311 npm run e2e     (a second run beside the first; its own folders)
 *
 * The flows run in this order against one server, each continuing from the
 * state the previous ones left (scripts/e2e/flows/). The last, identity, starts
 * a second server on the next port with no demo and an empty data folder.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { cleanPath } from './e2e/flows/clean-path';
import { compareTwoFiles } from './e2e/flows/compare';
import { conflicts } from './e2e/flows/conflicts';
import { documents } from './e2e/flows/documents';
import { editorAndChecks } from './e2e/flows/editor-and-checks';
import { identity } from './e2e/flows/identity';
import { kindsOfChange } from './e2e/flows/kinds-of-change';
import { outputDrivers } from './e2e/flows/output-drivers';
import { outputsAndHistory } from './e2e/flows/outputs-and-history';
import { realFiles } from './e2e/flows/real-files';
import { tablet } from './e2e/flows/tablet';
import { returnedCopies } from './e2e/flows/returned-copies';
import { sessionOf } from './e2e/api';
import { structuralMerge } from './e2e/flows/structural-merge';
import {
  RESULTS_FILE,
  SHOTS,
  chromePath,
  openBrowser,
  passedCount,
  prepare,
  resultsLog,
  startServer,
  stopServer,
} from './e2e/harness';
import { Ui } from './e2e/ui';

const FLOWS = [
  cleanPath,
  structuralMerge,
  conflicts,
  documents,
  returnedCopies,
  outputsAndHistory,
  compareTwoFiles,
  editorAndChecks,
  kindsOfChange,
  outputDrivers,
  realFiles,
  tablet,
  identity,
];

async function main(): Promise<void> {
  const chrome = chromePath();
  prepare();
  await startServer();
  // the browser starts as Marcus, the analyst; flows switch person from the top bar
  const { browser, page } = await openBrowser(chrome, await sessionOf('marcus'));
  const ui = new Ui(page);
  for (const flow of FLOWS) await flow(ui);
  await browser.close();
  console.log(
    `\nAll ${passedCount()} end-to-end checks passed. Screenshots in ${path.relative(process.cwd(), SHOTS)}/.`,
  );
  writeFileSync(RESULTS_FILE, resultsLog());
}

main()
  .catch((error: unknown) => {
    console.error('\nE2E FAILED:', error);
    process.exitCode = 1;
  })
  .finally(() => {
    stopServer();
    process.exit();
  });
