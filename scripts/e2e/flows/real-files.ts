/**
 * Files nobody made for this app: a budget workbook and a Word document from the wild, each
 * added to Fund II, changed in a draft, reviewed, merged and downloaded. On the way, Fund II's
 * reviewer (Sarah) and viewer (David) open the request and see only what their roles allow.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { api, json, rawVersion, workspaceNamed, type FileJson } from '../api';
import { DATA, assert, ok } from '../harness';
import type { Ui } from '../ui';

const REAL = path.resolve('tests/fixtures/real');
const FUND = 'Fund II Asset Management';

interface RealFile {
  name: string;
  /** where it lies in tests/fixtures/real */
  source: string;
  /** the part of the package the change is made in */
  part: string;
  /** the text the original shows, and what the draft changes it to */
  before: string;
  after: string;
  /** on screen, from the original: proof the app read the file and did not just store it */
  shown: string;
}

const BUDGET: RealFile = {
  name: 'simple-monthly-budget.xlsx',
  source: 'xlsx/simple-monthly-budget.xlsx',
  part: 'xl/worksheets/sheet1.xml',
  // Income 1, in C5
  before: '<v>2500</v>',
  after: '<v>2600</v>',
  shown: 'Income 1',
};
const SAMPLE_DOC: RealFile = {
  name: 'SampleDoc.docx',
  source: 'docx/SampleDoc.docx',
  part: 'word/document.xml',
  before: 'This is page two',
  after: 'This is page two, as revised',
  shown: 'I am a test document',
};

/** A copy of the file with one change, written beside the run's data. */
async function editedCopy(file: RealFile): Promise<string> {
  const zip = await JSZip.loadAsync(readFileSync(path.join(REAL, file.source)));
  const xml = (await zip.file(file.part)?.async('string')) ?? '';
  assert(xml.includes(file.before), `${file.name} holds “${file.before}” to change`);
  zip.file(file.part, xml.replace(file.before, file.after));
  const out = path.join(DATA, `edited-${file.name}`);
  writeFileSync(out, await zip.generateAsync({ type: 'nodebuffer' }));
  return out;
}

async function throughTheWholePath(ui: Ui, file: RealFile, checkRoles: boolean): Promise<void> {
  const { page } = ui;
  await ui.switchUser('marcus');
  const fund = await workspaceNamed(FUND);
  await ui.go(`/w/${fund.id}`);
  await ui.click('add-file');
  await ui.upload('add-file-input', path.join(REAL, file.source));
  // the button is enabled once the chosen file has reached the dialog
  await page.waitForFunction(
    () =>
      !(document.querySelector('[data-testid="add-file-submit"]') as HTMLButtonElement | null)
        ?.disabled,
  );
  await ui.click('add-file-submit');
  await page.waitForFunction(() => !document.querySelector('[data-testid="add-file-submit"]'));
  await ui.clickText('[data-testid="file-row"]', file.name);
  await page.waitForFunction(() => location.pathname.startsWith('/f/'));
  const fileId = ui.idInUrl('/f/');
  if (file === BUDGET) {
    await page.waitForSelector('[data-testid="preview-grid"]');
    await ui.waitText(file.shown);
    ok(`${file.name}: the file page shows its own content (“${file.shown}”)`);
  }

  await ui.click('start-draft');
  await ui.type('draft-name', `Real file: ${file.name}`);
  await ui.click('create-draft');
  await page.waitForFunction(() => location.pathname.startsWith('/d/'));
  await ui.upload('upload-input', await editedCopy(file));
  await ui.type('upload-message', 'One change to a real file');
  await ui.click('upload-submit');
  // the draft lists its changes once the upload is read
  await page.waitForSelector('[data-testid="draft-summary"]');
  await ui.click('ask-review');
  await ui.type('cr-title', `Change to ${file.name}`);
  await ui.click('open-cr');
  await page.waitForFunction(() => location.pathname.startsWith('/cr/'));
  const crId = ui.idInUrl('/cr/');
  await ui.click('tab-changes');
  await ui.waitText(file.shown);
  ok(`${file.name}: the change request's diff shows the file's own content`);
  await ui.shot(`real-${path.extname(file.name).slice(1)}-diff`);

  if (checkRoles) await rolesOnTheRequest(ui, crId);

  await ui.approveAs('elena', crId);
  await ui.switchUser('marcus');
  await ui.go(`/cr/${crId}`);
  await ui.mergeEnabled();
  await ui.click('merge-button');
  await ui.waitText('Merged into Main as version');

  const merged = await json<FileJson>(`/files/${fileId}`);
  const zip = await JSZip.loadAsync(await rawVersion(merged.main.id));
  const xml = (await zip.file(file.part)?.async('string')) ?? '';
  assert(xml.includes(file.after), `${file.name}: Main after the merge carries the change`);
  const download = await api(`/versions/${merged.main.id}/download`, 'marcus');
  assert(
    download.ok && (await download.arrayBuffer()).byteLength > 0,
    `${file.name}: the merged version downloads`,
  );
}

/** Fund II's reviewer may review but not merge; its viewer may only read. */
async function rolesOnTheRequest(ui: Ui, crId: number): Promise<void> {
  const { page } = ui;
  await ui.switchUser('sarah');
  await ui.go(`/cr/${crId}`);
  await page.waitForSelector('[data-testid="approve"]');
  await page.waitForSelector('[data-testid="role-note"]');
  const sarahMerge = await page.$('[data-testid="merge-button"]');
  assert(
    sarahMerge === null ||
      (await sarahMerge.evaluate((button) => (button as HTMLButtonElement).disabled)),
    'Fund II’s reviewer can approve but cannot merge, and is told why',
  );
  await ui.shot('roles-reviewer-on-a-request');

  await ui.switchUser('david');
  await ui.go(`/cr/${crId}`);
  await page.waitForSelector('[data-testid="role-note"]');
  assert(
    (await page.$('[data-testid="approve"]')) === null &&
      (await page.$('[data-testid="new-comment"]')) === null,
    'Fund II’s viewer gets no approve button and no comment box',
  );
  const note = await ui.textOf('[data-testid="role-note"]');
  assert(/viewer/.test(note), `the viewer is told why: “${note}”`);
  await ui.go(`/w/${(await workspaceNamed(FUND)).id}`);
  await page.waitForSelector('[data-testid="file-row"]');
  assert((await page.$('[data-testid="add-file"]')) === null, 'Fund II’s viewer cannot add a file');
  await ui.shot('roles-viewer-in-workspace');
}

export async function realFiles(ui: Ui): Promise<void> {
  console.log(
    '\nReal files: a budget workbook and a Word document, added, changed, merged, downloaded',
  );
  await throughTheWholePath(ui, BUDGET, true);
  await throughTheWholePath(ui, SAMPLE_DOC, false);
}
