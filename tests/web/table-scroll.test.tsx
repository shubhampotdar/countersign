// @vitest-environment jsdom
/**
 * A table wider than its box scrolls inside it: the box is then a named region the keyboard can
 * reach; a table that fits leaves no extra stop. The evidence pack and key outputs use it.
 */
import { render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { TableScroll } from '../../src/web/components/TableScroll';

/** jsdom lays nothing out: the widths a browser would give. */
function widths(scroll: number, client: number): void {
  vi.spyOn(HTMLElement.prototype, 'scrollWidth', 'get').mockReturnValue(scroll);
  vi.spyOn(HTMLElement.prototype, 'clientWidth', 'get').mockReturnValue(client);
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe(): void {}
      disconnect(): void {}
    },
  );
}

function table(): void {
  render(
    <TableScroll label="Reviews">
      <table>
        <tbody>
          <tr>
            <td>Sarah</td>
          </tr>
        </tbody>
      </table>
    </TableScroll>,
  );
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe('a table in a box', () => {
  it('wider than the box: a named region the keyboard reaches', () => {
    widths(620, 343);
    table();
    const region = screen.getByRole('region', { name: 'Reviews' });
    expect(region.getAttribute('tabindex')).toBe('0');
  });

  it('that fits: no region, no extra stop', () => {
    widths(343, 343);
    table();
    expect(screen.queryByRole('region')).toBeNull();
    expect(document.querySelector('.table-scroll')?.hasAttribute('tabindex')).toBe(false);
  });
});
