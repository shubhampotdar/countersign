/**
 * The request schemas of the contract, case by case: what each accepts and
 * what it refuses. These are the cases of the request readers the contract
 * replaced (A1), kept so none is lost.
 */
import { describe, expect, it } from 'vitest';
import { MergeBody, AddCommentBody } from '../../src/shared/api/change-requests';
import { IdParam } from '../../src/shared/api/common';
import { CellEdit, OpenChangeRequestBody, ParagraphEdit } from '../../src/shared/api/drafts';
import { WorkspaceSettingsBody } from '../../src/shared/api/workspaces';

const accepts = (
  schema: { safeParse(v: unknown): { success: boolean } },
  value: unknown,
): boolean => schema.safeParse(value).success;

describe('ids in a path', () => {
  it('are positive whole numbers, given as text', () => {
    expect(IdParam.parse('42')).toBe(42);
    for (const bad of ['0', '-3', '1.5', 'abc', '', '1e3'])
      expect(accepts(IdParam, bad), bad).toBe(false);
  });
});

describe('text and lists', () => {
  it('fill in a missing or empty text field, and refuse an object in its place', () => {
    expect(OpenChangeRequestBody.parse({}).title).toBe('');
    expect(accepts(OpenChangeRequestBody, { title: { $gt: '' } })).toBe(false);
  });

  it('read reviewers as a list, and refuse a single name, which would be read letter by letter', () => {
    expect(OpenChangeRequestBody.parse({ reviewers: ['elena', 'marcus'] }).reviewers).toEqual([
      'elena',
      'marcus',
    ]);
    expect(OpenChangeRequestBody.parse({}).reviewers).toEqual([]);
    expect(accepts(OpenChangeRequestBody, { reviewers: 'elena' })).toBe(false);
  });
});

const anchor = (value: unknown): boolean => accepts(AddCommentBody, { body: 'x', anchor: value });

describe('comment anchors', () => {
  it('are a cell or a paragraph', () => {
    expect(anchor({ sheet: 'Cash Flow', r: 12, c: 4, addr: 'D12' })).toBe(true);
    expect(anchor({ block: 3, excerpt: 'Notices must…' })).toBe(true);
  });

  it('may be left out, for a general comment', () => {
    expect(AddCommentBody.parse({ body: 'x' }).anchor).toBeUndefined();
    expect(anchor(null)).toBe(true);
  });

  it('refuse an anchor that names neither, or carries anything else', () => {
    for (const bad of [
      {},
      { sheet: 'Cash Flow' },
      { sheet: 'Cash Flow', r: 12, c: 4, script: 'x' },
      { block: -1 },
    ])
      expect(anchor(bad), JSON.stringify(bad)).toBe(false);
  });
});

describe('editor payloads', () => {
  it('read cell edits of each kind, and refuse an unknown kind', () => {
    for (const edit of [
      { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '=B3*2' },
      { kind: 'insertRow', sheet: 'Assumptions', row: 7 },
      { kind: 'deleteRow', sheet: 'Assumptions', row: 7 },
    ])
      expect(CellEdit.parse(edit)).toEqual(edit);
    expect(accepts(CellEdit, { kind: 'format', sheet: 'Assumptions', addr: 'B4' })).toBe(false);
  });

  it('take cell addresses up to the last cell of a sheet, XFD1048576', () => {
    expect(accepts(CellEdit, { kind: 'set', sheet: 'S', addr: 'XFD1048576', input: '' })).toBe(
      true,
    );
    expect(accepts(CellEdit, { kind: 'set', sheet: 'S', addr: 'XFE1', input: '' })).toBe(false);
  });

  it('read paragraph edits, and refuse an unknown operation', () => {
    expect(ParagraphEdit.parse({ index: 2, text: 'New wording' })).toEqual({
      index: 2,
      text: 'New wording',
    });
    expect(accepts(ParagraphEdit, { index: 2, text: 'x', op: 'move' })).toBe(false);
  });
});

describe('merge decisions and settings', () => {
  it('read conflict decisions as conflict id to decision', () => {
    const body = {
      resolutions: { 'Cash Flow!D12': 'branch' },
      mainVersionId: 3,
      draftVersionId: 7,
    };
    expect(MergeBody.parse(body)).toEqual(body);
    expect(accepts(MergeBody, { ...body, resolutions: { a: 1 } })).toBe(false);
    // a merge names the versions it was shown, always
    expect(accepts(MergeBody, { resolutions: {} })).toBe(false);
    expect(accepts(MergeBody, { resolutions: {}, mainVersionId: 3 })).toBe(false);
  });

  it('read workspace settings as JSON, where a number is a number', () => {
    expect(
      WorkspaceSettingsBody.parse({
        requiredApprovals: 2,
        requireChecks: true,
        impactBps: null,
        impactApprover: null,
      }),
    ).toEqual({ requiredApprovals: 2, requireChecks: true, impactBps: null, impactApprover: null });
    expect(accepts(WorkspaceSettingsBody, { requiredApprovals: '2' })).toBe(false);
  });
});
