// @vitest-environment jsdom
/**
 * What a merge did not carry is said wherever the merge is: the parts the merged file does not
 * hold (`lost`) and what a side changed that it does not have (`notCarried`), one list each, the
 * same way in the merge box, the evidence pack and, before merging, the merge page's footer.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { cleanup, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import type { EvidencePack } from '../../src/shared/api/evidence';
import { MergeLosses } from '../../src/web/components/MergeLosses';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import { MergedBox } from '../../src/web/pages/change-request/merge-box/MergedBox';
import { MergeDetails } from '../../src/web/pages/evidence/MergeRecord';
import { MergeFooter } from '../../src/web/pages/merge/MergeFooter';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import evidence from './fixtures/change-requests-20-evidence.json';
import { CR_5 } from './fixtures/typed';

const LOST = ['1 chart'];
const NOT_CARRIED = ['Fill colour of Model!B4, changed on the draft'];

function expectBoth(place: HTMLElement): void {
  const lost = within(place).getByTestId('merge-lost');
  const notCarried = within(place).getByTestId('merge-not-carried');
  expect(lost.textContent).toContain(LOST[0]);
  expect(notCarried.textContent).toContain(NOT_CARRIED[0]);
  expect(notCarried.textContent).toMatch(/not carried/i);
}

describe('what a merge did not carry', () => {
  it('in the merge box', () => {
    const data = {
      cr: { id: 5, status: 'merged', mergedBy: null, mergedAt: null },
      file: { name: 'Model.xlsx' },
      mergedVersion: null,
      mergeRecord: {
        id: 1,
        createdAt: '2026-12-10T10:00:00.000Z',
        mergedBy: 'priya',
        writer: 'patch',
        notices: [],
        selfCheck: null,
        lost: LOST,
        notCarried: NOT_CARRIED,
      },
    } as unknown as ChangeRequestPageData;
    render(
      <MemoryRouter>
        <MergedBox data={data} />
      </MemoryRouter>,
    );
    expectBoth(screen.getByTestId('merge-box'));
  });

  it('in the evidence pack', () => {
    const merge = {
      ...evidence.merge,
      lost: LOST,
      notCarried: NOT_CARRIED,
    } as unknown as NonNullable<EvidencePack['merge']>;
    const { container } = render(<MergeDetails merge={merge} />);
    expectBoth(container);
  });

  it('before merging, the footer says how many and links to the list in the page', () => {
    render(
      <MergeFooter
        decided={1}
        total={1}
        note=""
        noticeCount={0}
        notCarriedCount={NOT_CARRIED.length}
        canMerge
        busy={false}
        stillWorking={false}
        onMerge={() => undefined}
      />,
    );
    const said = screen.getByTestId('footer-not-carried');
    expect(said.textContent).toBe(
      `${NOT_CARRIED.length === 1 ? '1 thing' : `${NOT_CARRIED.length} things`} would not be carried: see the list.`,
    );
    expect(said.querySelector('a')?.getAttribute('href')).toBe('#merge-not-carried-list');
    expect(screen.queryByTestId('merge-not-carried')).toBeNull();
  });

  it('nothing to say: no list', () => {
    const merge = { ...evidence.merge, lost: [], notCarried: [] } as unknown as NonNullable<
      EvidencePack['merge']
    >;
    render(<MergeDetails merge={merge} />);
    expect(screen.queryByTestId('merge-lost')).toBeNull();
    expect(screen.queryByTestId('merge-not-carried')).toBeNull();
  });
});

describe('a very long word in what was not carried', () => {
  it('wraps inside the list rather than running past the page', () => {
    const word = `Sheet!${'A'.repeat(120)}`;
    render(<MergeLosses notCarried={[word]} />);
    const list = screen.getByTestId('merge-not-carried').closest('.merge-losses');
    expect(list).not.toBeNull();
    const css = readFileSync(path.join(__dirname, '../../src/web/styles/merge-box.css'), 'utf8');
    expect(/\.merge-losses\s*\{[^}]*overflow-wrap:\s*anywhere/.test(css)).toBe(true);
  });
});

/** The request page's merge box, with what merging now would not carry. */
function box(notCarried: string[] | undefined, notCarriedCount?: number): void {
  fakeApi({ '/bootstrap': bootstrap });
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <OpenMergeBox data={{ ...CR_5, notCarried, notCarriedCount }} reload={() => undefined} />
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('the request page, before Merge', () => {
  it('says what the merge would not carry, beside the merge button', () => {
    box(NOT_CARRIED);
    const listed = within(screen.getByTestId('merge-box')).getByTestId('merge-not-carried');
    expect(listed.textContent).toContain('Would not be carried into the merged file:');
    expect(listed.textContent).toContain(NOT_CARRIED[0]);
  });

  it.each([
    ['not known yet', undefined],
    ['nothing', []],
  ])('says nothing when it is %s', (_, notCarried) => {
    box(notCarried);
    expect(screen.queryByTestId('merge-not-carried')).toBeNull();
  });
});

/** What the server sends of a long list: the first few, and how many there are in all. */
const SHOWN = ['Fill colour of Model!B4', 'Fill colour of Model!B5', 'Fill colour of Model!B6'];
const IN_ALL = 62;

describe('a list longer than the server sends', () => {
  it('says the number in all as a total, never as "more" (one entry can name several things)', () => {
    render(<MergeLosses notCarried={SHOWN} notCarriedCount={IN_ALL} />);
    const listed = screen.getByTestId('merge-not-carried');
    expect(within(listed).getAllByRole('listitem')).toHaveLength(SHOWN.length);
    expect(listed.textContent).toContain(
      `${IN_ALL} things in all; the first ${SHOWN.length} are listed`,
    );
    expect(listed.textContent).not.toMatch(/more/);
  });

  it.each([
    ['every one is shown', SHOWN.length],
    ['the number in all is not known', undefined],
  ])('says no more when %s', (_, count) => {
    render(<MergeLosses notCarried={SHOWN} notCarriedCount={count} />);
    expect(screen.getByTestId('merge-not-carried').textContent).not.toMatch(/more|in all/);
  });

  it('in every place the list is said', () => {
    const more = `${IN_ALL} things in all; the first ${SHOWN.length} are listed`;
    const places: Array<() => HTMLElement> = [
      () => {
        box(SHOWN, IN_ALL);
        return screen.getByTestId('merge-box');
      },
      () => {
        const data = {
          cr: { id: 5, status: 'merged', mergedBy: null, mergedAt: null },
          file: { name: 'Model.xlsx' },
          mergedVersion: null,
          mergeRecord: {
            id: 1,
            createdAt: '2026-12-10T10:00:00.000Z',
            mergedBy: 'priya',
            writer: 'patch',
            notices: [],
            selfCheck: null,
            lost: [],
            notCarried: SHOWN,
            notCarriedCount: IN_ALL,
          },
        } as unknown as ChangeRequestPageData;
        render(
          <MemoryRouter>
            <MergedBox data={data} />
          </MemoryRouter>,
        );
        return screen.getByTestId('merge-box');
      },
      () => {
        const merge = {
          ...evidence.merge,
          lost: [],
          notCarried: SHOWN,
          notCarriedCount: IN_ALL,
        } as unknown as NonNullable<EvidencePack['merge']>;
        return render(<MergeDetails merge={merge} />).container;
      },
    ];
    for (const place of places) {
      const at = place();
      expect(within(at).getByTestId('merge-not-carried').textContent).toContain(more);
      cleanup();
    }
  });
});
