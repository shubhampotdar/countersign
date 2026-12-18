/**
 * The table of limits in docs/api.md is the one place every limit is listed: each row's allowance
 * is the server's, every limit the server keeps has a row, and each is at least twice the busiest
 * use measured, so someone clicking through the app as fast as they can never meets one.
 */
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { identityLimits, type LimitName } from '../../src/server/auth/core';
import { SENDS_PER_PERSON } from '../../src/shared/api/webhooks';
import { FOLDED_PER_SEARCH } from '../../src/server/work/tasks/context';
import { TIMED_OUT_PARSES } from '../../src/server/work/pool';

/**
 * What a request is charged against each row's limit beyond its one (api/index.ts): the words the
 * row's Cost cell gives for each charge, and the server's own numbers in them. Every other row
 * costs one, and says so first.
 */
const CHARGES: Record<string, readonly string[]> = {
  // folding a sheet's text for a search is charged to searches, never to the other reads
  Searches: [
    `1 for each ${FOLDED_PER_SEARCH === 1_000_000 ? 'million' : FOLDED_PER_SEARCH} characters folded`,
  ],
  'Files read again': [
    '1 for each workbook read again',
    `${TIMED_OUT_PARSES} for a task out of time`,
  ],
};

/** Each row's limits, in the order its allowance names them. */
const ROWS: Record<string, readonly (LimitName | 'webhookSends')[]> = {
  Uploads: ['uploads'],
  'Comparing two files': ['compare'],
  'Versions saved': ['edits'],
  'Rebase previews': ['rebasePreviews'],
  Comments: ['comments'],
  Reviews: ['reviews'],
  'Workspaces created': ['createWorkspace'],
  'Webhook pings, redeliveries': ['webhookSends'],
  'Single conflicts': ['conflictReads'],
  'Evidence packs': ['evidencePacks'],
  'Evidence pack list pages': ['evidencePages'],
  'Merged-file diffs': ['mergedDiffs'],
  'Parts of a sheet': ['sheetWindows'],
  'Traces of a cell': ['traces'],
  Searches: ['finds'],
  Comparisons: ['comparisons'],
  'Files read again': ['parses'],
  'Changes of person': ['demoSignIn'],
  'Failed sign-ins': ['signInByAddress', 'signInByAccountAndAddress', 'signInByAccount'],
  Setup: ['setup'],
  'Password checks': ['password'],
  'Reset links asked for': ['resetRequests'],
  'Reset links used': ['resetLinks'],
  'Invitation links used': ['invitationLinks'],
  'Invitations sent': ['invite'],
};

const UNIT_MINUTES: Record<string, number> = { minute: 1, minutes: 1, hour: 60 };

/** The table's rows by their first cell: the cells after it, trimmed. */
function table(): Map<string, string[]> {
  const doc = readFileSync(resolve('docs/api.md'), 'utf8');
  const start = doc.indexOf('| Limit ');
  if (start < 0) throw new Error('docs/api.md has no table of limits');
  const rows = new Map<string, string[]>();
  for (const line of doc.slice(start).split('\n')) {
    if (!line.startsWith('|')) break;
    const [name, ...rest] = line
      .split('|')
      .slice(1, -1)
      .map((cell) => cell.trim());
    if (name !== 'Limit' && !/^-+$/.test(name)) rows.set(name, rest);
  }
  return rows;
}

/** "120 in 15 minutes", "60 a minute", "20 an hour", "30; 10; 100 in 15 minutes": each count, and the window. */
function allowance(text: string): { counts: number[]; minutes: number } {
  const m = /^([\d; ]+?) (?:a|an|in (\d+)) (minutes?|hour)$/.exec(text);
  if (!m) throw new Error(`An allowance the test cannot read: ${text}`);
  return {
    counts: m[1].split(';').map((n) => Number(n.trim())),
    minutes: Number(m[2] ?? 1) * UNIT_MINUTES[m[3]],
  };
}

/** What a limit allows, as the server keeps it. */
function kept(name: LimitName | 'webhookSends'): { max: number; minutes: number } {
  if (name === 'webhookSends') return SENDS_PER_PERSON;
  const limit = identityLimits(() => 0)[name] as unknown as { max: number; windowMs: number };
  return { max: limit.max, minutes: limit.windowMs / 60_000 };
}

describe('the table of limits', () => {
  const rows = table();

  /** The cells of the row `name`, after its first. */
  const cells = (name: string): string[] => {
    const row = rows.get(name);
    if (!row) throw new Error(`No row for ${name}`);
    return row;
  };

  it('lists every limit the server keeps, once', () => {
    const listed = Object.values(ROWS).flat();
    expect(new Set(listed).size).toBe(listed.length);
    const all = [...Object.keys(identityLimits(() => 0)), 'webhookSends'];
    expect([...listed].toSorted()).toEqual(all.toSorted());
    expect([...rows.keys()].toSorted()).toEqual(Object.keys(ROWS).toSorted());
  });

  it('says what each allows, as the server keeps it', () => {
    for (const [name, limits] of Object.entries(ROWS)) {
      const { counts, minutes } = allowance(cells(name)[2]);
      expect(
        limits.map((limit) => kept(limit)),
        name,
      ).toEqual(counts.map((max) => ({ max, minutes })));
    }
  });

  it('says what each request costs against it, as the server charges it', () => {
    for (const name of Object.keys(ROWS)) {
      const cost = cells(name)[3];
      expect(cost, name).toMatch(/^1\b/);
      for (const charge of CHARGES[name] ?? []) expect(cost, name).toContain(charge);
    }
    // folding is charged to one limit alone
    const folding = Object.keys(ROWS).filter((name) => cells(name)[3].includes('folded'));
    expect(folding).toEqual(['Searches']);
  });

  it('sets each at least twice the busiest use measured', () => {
    for (const [name, limits] of Object.entries(ROWS)) {
      const measured = cells(name)[4];
      // a measure in words (one for each page turned) or with a note is said, not counted
      if (!/^\d+$/.test(measured)) continue;
      const most = Math.min(...limits.map((limit) => kept(limit).max));
      expect(Number(measured) * 2, `${name}: ${measured} of ${most}`).toBeLessThanOrEqual(most);
    }
  });
});
