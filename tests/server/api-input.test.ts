/**
 * The request readers every API route uses: they return values in the type
 * the workflow expects, or throw a 400 that says what was wrong.
 */
import { describe, expect, it } from 'vitest';
import {
  anchor,
  cellEdits,
  id,
  paragraphEdits,
  resolutions,
  text,
  textList,
  workspaceSettings,
} from '../../src/server/api/http';
import { HttpError } from '../../src/server/errors';

function rejection(fn: () => unknown): { status: number; message: string } {
  try {
    fn();
  } catch (e) {
    if (e instanceof HttpError) return { status: e.status, message: e.message };
    throw e;
  }
  throw new Error('expected an HttpError');
}

describe('ids', () => {
  it('accepts positive integers given as text, as they arrive in URLs', () => {
    expect(id('42')).toBe(42);
  });

  it('rejects zero, negatives, fractions and words with a 400 naming the field', () => {
    for (const bad of ['0', '-3', '1.5', 'abc', undefined])
      expect(rejection(() => id(bad, 'version'))).toEqual({ status: 400, message: 'Bad version' });
  });
});

describe('text fields', () => {
  it('treats a missing or empty field as the fallback', () => {
    expect(text({}, 'title', 'Untitled')).toBe('Untitled');
    expect(text({ title: '' }, 'title', 'Untitled')).toBe('Untitled');
  });

  it('rejects an object where text is expected', () => {
    expect(rejection(() => text({ title: { $gt: '' } }, 'title')).status).toBe(400);
  });

  it('reads a list of user ids and refuses a single string, which would be read letter by letter', () => {
    expect(textList({ reviewers: ['elena', 'marcus'] }, 'reviewers')).toEqual(['elena', 'marcus']);
    expect(textList({}, 'reviewers')).toEqual([]);
    expect(rejection(() => textList({ reviewers: 'elena' }, 'reviewers')).status).toBe(400);
  });
});

describe('comment anchors', () => {
  it('keeps the known fields of a cell anchor and drops anything else', () => {
    const body = { anchor: { sheet: 'Cash Flow', r: 12, c: 4, addr: 'D12', script: 'x' } };
    expect(anchor(body, 'anchor')).toEqual({ sheet: 'Cash Flow', r: 12, c: 4, addr: 'D12' });
  });

  it('accepts a paragraph anchor with an excerpt', () => {
    expect(anchor({ anchor: { block: 3, excerpt: 'Notices must…' } }, 'anchor')).toEqual({
      block: 3,
      excerpt: 'Notices must…',
    });
  });

  it('treats a missing anchor as a general comment', () => {
    expect(anchor({}, 'anchor')).toBeNull();
  });

  it('rejects an anchor that names neither a cell nor a paragraph', () => {
    expect(rejection(() => anchor({ anchor: { sheet: 'Cash Flow' } }, 'anchor')).status).toBe(400);
  });
});

describe('editor payloads', () => {
  it('reads cell edits of each kind', () => {
    const body = {
      edits: [
        { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '=B3*2' },
        { kind: 'insertRow', sheet: 'Assumptions', row: 7 },
      ],
    };
    expect(cellEdits(body)).toEqual(body.edits);
  });

  it('rejects an edit of an unknown kind', () => {
    const body = { edits: [{ kind: 'format', sheet: 'Assumptions', addr: 'B4' }] };
    expect(rejection(() => cellEdits(body)).status).toBe(400);
  });

  it('reads paragraph edits and rejects an unknown operation', () => {
    expect(paragraphEdits({ blocks: [{ index: 2, text: 'New wording' }] })).toEqual([
      { index: 2, text: 'New wording' },
    ]);
    const bad = { blocks: [{ index: 2, text: 'x', op: 'move' }] };
    expect(rejection(() => paragraphEdits(bad)).status).toBe(400);
  });
});

describe('merge decisions and settings', () => {
  it('reads conflict decisions as conflict id -> decision', () => {
    const body = { resolutions: { 'Cash Flow!D12': 'branch' } };
    expect(resolutions(body)).toEqual(body.resolutions);
    expect(rejection(() => resolutions({ resolutions: { a: 1 } })).status).toBe(400);
  });

  it('reads workspace settings from a form, where numbers can arrive as text', () => {
    const body = {
      requiredApprovals: '2',
      requireChecks: true,
      impactBps: '',
      impactApprover: null,
    };
    expect(workspaceSettings(body)).toEqual({
      requiredApprovals: 2,
      requireChecks: true,
      dismissStale: undefined,
      impactBps: null,
      impactApprover: null,
    });
  });
});
