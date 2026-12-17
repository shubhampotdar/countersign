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
import { collaboration } from './e2e/flows/collaboration';
import { compareTwoFiles } from './e2e/flows/compare';
import { conflicts } from './e2e/flows/conflicts';
import { documents } from './e2e/flows/documents';
import { editorAndChecks } from './e2e/flows/editor-and-checks';
import { identity } from './e2e/flows/identity';
import { itemsAndConflicts } from './e2e/flows/items-and-conflicts';
import { lostSave } from './e2e/flows/lost-save';
import { oddAnswers } from './e2e/flows/odd-answers';
import { overBudget } from './e2e/flows/over-budget';
import { twoTabs } from './e2e/flows/two-tabs';
import { keyboardEditors } from './e2e/flows/keyboard-editors';
import { selfCheckReal } from './e2e/flows/self-check-real';
import { stalePages } from './e2e/flows/stale-pages';
import { kindsOfChange } from './e2e/flows/kinds-of-change';
import { outputDrivers } from './e2e/flows/output-drivers';
import { outputsAndHistory } from './e2e/flows/outputs-and-history';
import { realFiles } from './e2e/flows/real-files';
import { tablet } from './e2e/flows/tablet';
import { returnedCopies } from './e2e/flows/returned-copies';
import { reviewRules } from './e2e/flows/review-rules';
import { signIn } from './e2e/api';
import { putOnNewer } from './e2e/flows/put-on-newer';
import { replaceEdit } from './e2e/flows/replace-edit';
import { docCardKinds } from './e2e/flows/doc-card-kinds';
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
import { contrastChecked } from './e2e/contrast';
import { widthsChecked } from './e2e/widths';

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
  itemsAndConflicts,
  replaceEdit,
  docCardKinds,
  putOnNewer,
  collaboration,
  stalePages,
  lostSave,
  oddAnswers,
  selfCheckReal,
  overBudget,
  twoTabs,
  keyboardEditors,
  tablet,
  reviewRules,
  identity,
];

/**
 * `E2E_ONLY=itemsAndConflicts,stalePages`: only those flows, by name, for working on them; a flow
 * may rely on what an earlier one left, so the full run is the one that counts, and only it writes
 * the results file.
 */
const ONLY = process.env.E2E_ONLY?.split(',').map((name) => name.trim());

/** "7 min 40 s": how long the run took, to keep an eye on as flows are added. */
function minutesSince(started: number): string {
  const seconds = Math.round((Date.now() - started) / 1000);
  return `${Math.floor(seconds / 60)} min ${seconds % 60} s`;
}

async function main(): Promise<void> {
  const flows = ONLY ? FLOWS.filter((flow) => ONLY.includes(flow.name)) : FLOWS;
  if (ONLY && flows.length !== ONLY.length)
    throw new Error(`E2E_ONLY names a flow there is not: ${ONLY.join(', ')}`);
  const started = Date.now();
  const chrome = chromePath();
  prepare();
  await startServer();
  // the browser starts as Marcus, the analyst; flows switch person from the top bar
  const { browser, page } = await openBrowser(chrome, await signIn('marcus'));
  const ui = new Ui(page);
  for (const flow of flows) await flow(ui);
  widthsChecked();
  contrastChecked();
  await browser.close();
  console.log(
    `\nAll ${passedCount()} end-to-end checks passed in ${minutesSince(started)}. Screenshots in ${path.relative(process.cwd(), SHOTS)}/.`,
  );
  if (!ONLY) writeFileSync(RESULTS_FILE, resultsLog());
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
