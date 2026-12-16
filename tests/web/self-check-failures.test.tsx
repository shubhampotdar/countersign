// @vitest-environment jsdom
/**
 * Wherever the web shows a failed self-check, it gives the problems as the server lists them (the
 * first three, then how many more) and the way through when the engine gave one: never only the
 * first line, which since the engine split its advice out is a problem, not what to do.
 */
import { render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import type { EvidencePack } from '../../src/shared/api/evidence';
import type { EventData } from '../../src/shared/api/records';
import { describe as describeEvent } from '../../src/web/components/timeline/describe';
import { MergedBox } from '../../src/web/pages/change-request/merge-box/MergedBox';
import { AuditTrail, MergeDetails } from '../../src/web/pages/evidence/MergeRecord';
import evidence from './fixtures/change-requests-20-evidence.json';
import engineSaid from './fixtures/engine-self-check-failed.json';

const PROBLEMS = [
  'Excel would repair the merged file on opening: the column widths overlap',
  'Draft’s column “Rent” is missing from the merged file.',
  'Main’s sheet “Notes” is missing from the merged file.',
  'The defined name “Total” points nowhere.',
  'Cell Rent!B2 holds the wrong value.',
];
const WAY = 'Make the column change on its own draft, merge that, then merge this one.';
const FAILED = {
  ok: false,
  confirmed: { fromMain: 0, fromDraft: 0, decisions: 0 },
  residue: PROBLEMS,
  wayThrough: WAY,
};

/** The first three problems shown, the rest counted, and the fourth not shown. */
function expectProblems(place: HTMLElement, more = 2): void {
  for (const problem of PROBLEMS.slice(0, 3)) {
    expect(place.textContent).toContain(problem.replace(/\.$/, ''));
  }
  expect(place.textContent).toContain(`and ${more} more`);
  expect(place.textContent).not.toContain(PROBLEMS[3]);
}

describe('a failed self-check', () => {
  it('in the merge box: the problems and the way through', () => {
    const data = {
      cr: { id: 5, status: 'merged', mergedBy: null, mergedAt: null },
      mergedVersion: null,
      mergeRecord: {
        id: 1,
        createdAt: '2026-12-10T10:00:00.000Z',
        mergedBy: 'priya',
        writer: 'patch',
        notices: [],
        selfCheck: FAILED,
      },
    } as unknown as ChangeRequestPageData;
    render(
      <MemoryRouter>
        <MergedBox data={data} />
      </MemoryRouter>,
    );
    const box = screen.getByTestId('merge-box');
    expectProblems(box);
    expect(box.textContent).toContain(WAY);
  });

  it('in the evidence pack’s merge record: the problems and the way through', () => {
    const merge = { ...evidence.merge, selfCheck: FAILED } as unknown as NonNullable<
      EvidencePack['merge']
    >;
    render(<MergeDetails merge={merge} />);
    const record = screen.getByTestId('evidence-selfcheck');
    expectProblems(record);
    expect(record.textContent).toContain(WAY);
  });

  it('in the evidence pack’s refused attempts: each attempt’s problems and way through', () => {
    const merge = {
      ...evidence.merge,
      refusedAttempts: [
        {
          at: '2026-11-06T22:00:00.000Z',
          by: evidence.merge.by,
          residue: PROBLEMS.slice(0, 4),
          wayThrough: WAY,
        },
      ],
    } as unknown as NonNullable<EvidencePack['merge']>;
    render(<MergeDetails merge={merge} />);
    const attempts = screen.getByTestId('evidence-refused-attempts');
    expectProblems(attempts, 1);
    expect(attempts.textContent).toContain(WAY);
  });

  it('in the evidence pack’s audit trail: the problems and the way through', () => {
    const pack = {
      ...evidence,
      auditTrail: [
        {
          at: '2026-11-06T22:00:00.000Z',
          by: evidence.merge.by,
          event: 'cr.merge_check_failed',
          data: { residue: PROBLEMS, wayThrough: WAY },
        },
      ],
    } as unknown as EvidencePack;
    render(<AuditTrail pack={pack} />);
    const entry = within(screen.getByRole('table')).getByText(/merge check failed/);
    expectProblems(entry);
    expect(entry.textContent).toContain(WAY);
  });

  it('in the timeline: the problems and the way through', () => {
    renderTimelineEntry({ residue: PROBLEMS, wayThrough: WAY });
    expectProblems(screen.getByTestId('entry'));
    expect(screen.getByTestId('entry').textContent).toContain(WAY);
  });

  it('in the timeline, an event that shows its first problems: counted against all of them', () => {
    renderTimelineEntry({ residue: PROBLEMS, residueCount: 45, wayThrough: WAY });
    expectProblems(screen.getByTestId('entry'), 42);
  });

  it('in the timeline, with no way through from the engine: the problems only', () => {
    renderTimelineEntry({ residue: PROBLEMS });
    expectProblems(screen.getByTestId('entry'));
    expect(screen.getByTestId('entry').textContent).not.toContain(WAY);
  });
});

function renderTimelineEntry(data: EventData, type = 'cr.merge_check_failed'): void {
  render(
    <MemoryRouter>
      <p data-testid="entry">
        {describeEvent({
          id: 1,
          workspaceId: 1,
          fileId: 1,
          crId: 5,
          type,
          actorId: null,
          data,
          createdAt: '2026-12-10T10:00:00.000Z',
        })}
      </p>
    </MemoryRouter>,
  );
}

describe('a merge in the timeline', () => {
  it('says how many conflicts were decided each way, not each decision', () => {
    renderTimelineEntry(
      { conflictsResolved: 16, choices: { main: 12, branch: 3, custom: 1 } },
      'cr.merged',
    );
    expect(screen.getByTestId('entry').textContent).toContain(
      'deciding 16 conflicts (12 kept Main, 3 used the draft, 1 typed a value)',
    );
  });
});

/**
 * The engine's own answer for a real merge that fails (a column inserted on a sheet whose Excel
 * table a formula uses: the rebuilt file drops the table), recorded by the engine track from
 * 1-starting-point, 2-main and 3-draft-column-inserted.xlsx. One problem and a way through.
 */
describe('a failed self-check, as the engine said it for a real merge', () => {
  const { residue, wayThrough } = engineSaid;
  const said = (place: HTMLElement): void => {
    expect(place.textContent).toContain(residue[0]);
    expect(place.textContent).toContain(wayThrough);
    expect(place.textContent).not.toMatch(/and \d+ more/);
  };
  const failed = {
    ok: false,
    confirmed: { fromMain: 0, fromDraft: 0, decisions: 0 },
    residue,
    wayThrough,
  };

  it('in the merge box', () => {
    const data = {
      cr: { id: 5, status: 'merged', mergedBy: null, mergedAt: null },
      mergedVersion: null,
      mergeRecord: {
        id: 1,
        createdAt: '2026-12-10T10:00:00.000Z',
        mergedBy: 'priya',
        writer: engineSaid.writer,
        notices: [],
        selfCheck: failed,
      },
    } as unknown as ChangeRequestPageData;
    render(
      <MemoryRouter>
        <MergedBox data={data} />
      </MemoryRouter>,
    );
    said(screen.getByTestId('merge-box'));
  });

  it('in the evidence pack’s merge record and refused attempts', () => {
    const merge = {
      ...evidence.merge,
      selfCheck: failed,
      refusedAttempts: [
        { at: '2026-12-10T10:00:00.000Z', by: evidence.merge.by, residue, wayThrough },
      ],
    } as unknown as NonNullable<EvidencePack['merge']>;
    render(<MergeDetails merge={merge} />);
    said(screen.getByTestId('evidence-selfcheck'));
    said(screen.getByTestId('evidence-refused-attempts'));
  });

  it('in the evidence pack’s audit trail', () => {
    const pack = {
      ...evidence,
      auditTrail: [
        {
          at: '2026-12-10T10:00:00.000Z',
          by: evidence.merge.by,
          event: 'cr.merge_check_failed',
          data: { residue, wayThrough, writer: engineSaid.writer },
        },
      ],
    } as unknown as EvidencePack;
    render(<AuditTrail pack={pack} />);
    said(within(screen.getByRole('table')).getByText(/merge check failed/));
  });

  it('in the timeline', () => {
    renderTimelineEntry({ residue, wayThrough, writer: 'rebuild' });
    said(screen.getByTestId('entry'));
  });
});
