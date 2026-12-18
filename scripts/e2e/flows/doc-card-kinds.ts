/**
 * Every option of every newer Word conflict, merged for real (fourteenth web look, must 3): a
 * paragraph both sides moved, one moved and edited on one side and edited on the other, one
 * rewritten on one side and edited on the other, and one deleted on one side and moved and edited
 * on the other. One copy of the seeded office lease holds all four, each on a paragraph of its own;
 * a round chooses one option on each card (and a typed wording where the card takes one), merges,
 * and Main then holds what each option said, each paragraph once. Four rounds cover every option.
 * An option the preview shows but the merge refuses (the self-check's "Unexplained paragraph")
 * fails here.
 *
 * Saving a version is limited to 60 a minute, and in demo mode the limit is per network address and
 * sample person, so the flows that save as the same person share it: this one saves two versions a
 * round, eight in all, and a save the server still turns away waits the minute it asks for and is
 * tried once more.
 */
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type { ElementHandle } from 'puppeteer-core';
import { parseDocx } from '../../../src/engine';
import { json, post, rawVersion, type ChangeRequestJson, type FileJson } from '../api';
import { assert, ok, sleep } from '../harness';
import type { Ui } from '../ui';
import {
  addFile,
  approve,
  asPerson,
  mergeNow,
  openRequest,
  sendJson,
  startDraft,
  type Caller,
} from '../workflow';

const marcus = asPerson('marcus');
const elena = asPerson('elena');
const sarah = asPerson('sarah');
/** the workspace each copy goes in, as the replaced-row flow's do */
const HARBOR_WAY = 1;
/** the seeded tenant change request: its file is the office lease copied for each round */
const SEEDED_DOC_REQUEST = 6;
/** a little over the server's window for saves, when it turns one away */
const SAVE_RETRY_MS = 61_000;

interface Block {
  text: string;
}
type BlockEdit =
  | { index: number; text: string }
  | { index: number; op: 'delete' }
  | { index: number; op: 'insertAfter'; text: string };
/** the index of the paragraph that starts so */
type Find = (starts: string) => number;

/** One option to merge, and what Main must hold after it. */
interface Pick {
  /** the option's key, or `custom:` and a typed wording */
  choice: string;
  holds: (texts: string[], original: string) => string | null;
}

interface Case {
  name: string;
  /** the conflict's id starts so */
  idStarts: string;
  /** the paragraph the case is about, by its first words */
  starts: string;
  main: (find: Find, text: string) => BlockEdit[];
  draft: (find: Find, text: string) => BlockEdit[];
  picks: Pick[];
}

/** null when `needle` is in exactly one paragraph, else what is wrong. */
function once(texts: string[], needle: string): string | null {
  const count = texts.filter((text) => text.includes(needle)).length;
  return count === 1 ? null : `“${needle.slice(0, 40)}” is in ${count} paragraphs, not one`;
}
function none(texts: string[], needle: string): string | null {
  return texts.some((text) => text.includes(needle))
    ? `“${needle.slice(0, 40)}” is still there`
    : null;
}
function typed(words: string): Pick {
  return { choice: `custom:${words}`, holds: (texts) => once(texts, words) };
}
/** the paragraph moved: there once, wherever it went */
const movedOnce = (texts: string[], original: string): string | null => once(texts, original);

const CASES: Case[] = [
  {
    name: 'both moved it to different places',
    idStarts: 'paramove|',
    starts: 'Tenant shall pay its proportionate share',
    main: (find, text) => [
      { index: find('Tenant shall pay its proportionate share'), op: 'delete' },
      { index: find('Tenant shall use the Premises'), op: 'insertAfter', text },
    ],
    draft: (find, text) => [
      { index: find('Tenant shall pay its proportionate share'), op: 'delete' },
      { index: find('Landlord leases to Tenant'), op: 'insertAfter', text },
    ],
    picks: [
      { choice: 'main', holds: movedOnce },
      { choice: 'branch', holds: movedOnce },
    ],
  },
  {
    name: 'moved and edited on one side, edited on the other',
    idStarts: 'paramoved|',
    starts: 'Landlord shall provide a tenant improvement allowance',
    main: (find, text) => [
      { index: find('Landlord shall provide a tenant improvement allowance'), op: 'delete' },
      {
        index: find('Tenant shall not assign this Lease'),
        op: 'insertAfter',
        text: `${text} (MOVED BY MAIN)`,
      },
    ],
    draft: (find, text) => [
      {
        index: find('Landlord shall provide a tenant improvement allowance'),
        text: `${text} (EDITED IN THE DRAFT)`,
      },
    ],
    picks: [
      {
        choice: 'main',
        holds: (texts) => once(texts, '(MOVED BY MAIN)') ?? none(texts, '(EDITED IN THE DRAFT)'),
      },
      {
        choice: 'branch',
        holds: (texts) => once(texts, '(EDITED IN THE DRAFT)') ?? none(texts, '(MOVED BY MAIN)'),
      },
      {
        choice: 'base',
        holds: (texts, original) =>
          none(texts, '(MOVED BY MAIN)') ??
          none(texts, '(EDITED IN THE DRAFT)') ??
          once(texts, original),
      },
      typed('Typed wording for the moved and edited paragraph.'),
    ],
  },
  {
    name: 'rewritten on one side, edited on the other',
    idStarts: 'pararewrite|',
    starts: 'Each of the following is an event of default',
    main: (find) => [
      {
        index: find('Each of the following is an event of default'),
        text: 'MAIN REWRITE: Tenant is in default if it fails to pay rent within ten days of notice.',
      },
    ],
    draft: (find, text) => [
      { index: find('Each of the following is an event of default'), text: `${text} (REWORDED)` },
    ],
    picks: [
      {
        choice: 'main',
        holds: (texts) => once(texts, 'MAIN REWRITE') ?? none(texts, '(REWORDED)'),
      },
      {
        choice: 'branch',
        holds: (texts) => once(texts, '(REWORDED)') ?? none(texts, 'MAIN REWRITE'),
      },
      {
        choice: 'base',
        holds: (texts, original) =>
          none(texts, 'MAIN REWRITE') ?? none(texts, '(REWORDED)') ?? once(texts, original),
      },
      typed('Typed wording for the rewritten paragraph.'),
    ],
  },
  {
    name: 'deleted on one side, moved and edited on the other',
    idStarts: 'paradel|',
    starts: 'Notices must be in writing',
    main: (find) => [{ index: find('Notices must be in writing'), op: 'delete' }],
    draft: (find, text) => [
      { index: find('Notices must be in writing'), op: 'delete' },
      {
        index: find('This Office Lease (this'),
        op: 'insertAfter',
        text: `${text} (MOVED IN THE DRAFT)`,
      },
    ],
    picks: [
      {
        choice: 'delete',
        holds: (texts, original) => none(texts, '(MOVED IN THE DRAFT)') ?? none(texts, original),
      },
      { choice: 'keep', holds: (texts) => once(texts, '(MOVED IN THE DRAFT)') },
    ],
  },
];
/** enough rounds for the case with the most options; one with fewer takes its options again */
const ROUNDS = Math.max(...CASES.map((c) => c.picks.length));

async function blocksOf(versionId: number): Promise<Block[]> {
  return (await parseDocx(await rawVersion(versionId))).blocks;
}

/** Each case's edits on one side, all in one saved version. */
async function docEdit(
  call: Caller,
  user: string,
  draftId: number,
  side: 'main' | 'draft',
): Promise<void> {
  const draft = await json<{ head: { id: number } }>(`/drafts/${draftId}`, user);
  const blocks = await blocksOf(draft.head.id);
  const find: Find = (starts) => {
    const index = blocks.findIndex((block) => block.text.startsWith(starts));
    if (index < 0) throw new Error(`the lease has no paragraph starting “${starts}”`);
    return index;
  };
  const edits = CASES.flatMap((c) => c[side](find, blocks[find(c.starts)].text));
  const body = {
    blocks: edits,
    message: `Paragraph edits (${side})`,
    headVersionId: draft.head.id,
  };
  const save = (): Promise<unknown> => sendJson(call, `/drafts/${draftId}/doc-edits`, body);
  await save().catch(async (error: unknown) => {
    if (!String(error).includes(': 429 ')) throw error;
    await sleep(SAVE_RETRY_MS);
    await save();
  });
}

/** A fresh copy of the lease with both sides of every case: the draft's request, Main changed. */
async function setUp(copy: string, tag: string): Promise<{ crId: number; fileId: number }> {
  const file = await addFile(marcus, HARBOR_WAY, copy);
  const draftId = await startDraft(marcus, file.id, `Draft ${tag}`);
  await docEdit(marcus, 'marcus', draftId, 'draft');
  const crId = await openRequest(marcus, draftId, `Request ${tag}`, []);
  await approve(sarah, crId);
  const mainDraft = await startDraft(elena, file.id, `Main ${tag}`);
  await docEdit(elena, 'elena', mainDraft, 'main');
  const mainRequest = await openRequest(elena, mainDraft, `Main ${tag}`, []);
  await approve(sarah, mainRequest);
  await mergeNow(elena, mainRequest);
  return { crId, fileId: file.id };
}

/**
 * Chooses on one card: a side to click, a named option, or a wording typed. Each is brought to
 * the middle of the window first, as a person would scroll to it: low on the page, it can sit
 * under the sticky merge footer while counting as in view.
 */
async function choose(card: ElementHandle, choice: string): Promise<void> {
  const centred = async (selector: string): Promise<ElementHandle> => {
    const element = await card.$(selector);
    if (!element) throw new Error(`the card has no ${selector}`);
    await element.evaluate((node) => node.scrollIntoView({ block: 'center' }));
    return element;
  };
  if (choice.startsWith('custom:')) {
    const box = await centred('[data-testid="custom-input"]');
    await box.click();
    await box.evaluate((area) => (area as HTMLTextAreaElement).select());
    await box.type(choice.slice('custom:'.length));
    return;
  }
  const side = await card.$(`[data-testid="choose-${choice}"]:not([aria-disabled="true"])`);
  await (
    await centred(side ? `[data-testid="choose-${choice}"]` : `[data-testid="option-${choice}"]`)
  ).click();
}

export async function docCardKinds(ui: Ui): Promise<void> {
  console.log('\nEvery option of every newer Word conflict, merged');
  const seeded = await json<ChangeRequestJson>(`/change-requests/${SEEDED_DOC_REQUEST}`);
  const dir = mkdtempSync(path.join(tmpdir(), 'doc-card-kinds-'));
  const lease = await rawVersion(seeded.main.id);
  const original = await blocksOf(seeded.main.id);
  const originalOf = (c: Case): string =>
    original.find((block) => block.text.startsWith(c.starts))?.text ?? c.starts;
  await ui.go('/');
  await ui.switchUser('marcus');
  for (let round = 0; round < ROUNDS; round += 1) {
    const picks = new Map(CASES.map((c) => [c, c.picks[round % c.picks.length]]));
    // a workspace holds one file of a name, so each copy is named for its round
    const copy = path.join(dir, `Office lease copy ${round + 1}.docx`);
    writeFileSync(copy, lease);
    const { crId, fileId } = await setUp(copy, `round ${round + 1} ${Date.now() % 100_000}`);
    const preview = await post<{ conflicts: { id: string }[] }>(
      `/change-requests/${crId}/merge-preview`,
      {},
      'marcus',
    );
    // the cards are drawn in the preview's order: each is matched to its case by its id
    const cases = preview.conflicts.map((conflict) =>
      CASES.find((c) => conflict.id.startsWith(c.idStarts)),
    );
    assert(
      cases.length === CASES.length &&
        new Set(cases).size === CASES.length &&
        !cases.includes(undefined),
      `round ${round + 1}: one conflict of each kind (${preview.conflicts.map((x) => x.id).join(', ')})`,
    );
    await ui.go(`/cr/${crId}/merge`);
    await ui.visible('conflict');
    const cards = await ui.page.$$('[data-testid="conflict"]');
    for (const [at, c] of cases.entries()) {
      if (c) await choose(cards[at], picks.get(c)?.choice ?? '');
    }
    await ui.waitText(`${CASES.length} of ${CASES.length} decided`);
    const chosen = cases.map((c) => `${c?.name}: “${picks.get(c as Case)?.choice}”`).join('; ');
    await ui.press('complete-merge').catch(async (error: unknown) => {
      // say what held the merge: the cards as chosen, and any notice on the page
      const shown = await ui.page.$eval('main', (main) => (main as HTMLElement).innerText);
      throw new Error(
        `round ${round + 1} (${chosen}): the merge could not be completed. The page said:\n${shown.slice(0, 3000)}`,
        { cause: error },
      );
    });
    await ui.waitText('Merged into Main as version');
    const file = await json<FileJson>(`/files/${fileId}`);
    const texts = (await blocksOf(file.main.id)).map((block) => block.text);
    for (const c of CASES) {
      const pick = picks.get(c);
      const wrong = pick ? pick.holds(texts, originalOf(c)) : 'no option chosen';
      assert(
        wrong === null,
        `${c.name}, “${pick?.choice.slice(0, 30)}”: Main holds what it said (${wrong})`,
      );
    }
    ok(`round ${round + 1}: ${chosen.replaceAll('custom:', 'typed: ')}, merged as chosen`);
  }
  ok('every option of every kind merges, and Main holds what each said');
}
