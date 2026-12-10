/** Words for where a conflict is and how many need deciding, as a person reads them. */
import { describe, expect, it } from 'vitest';
import { mainStatus } from '../../src/web/pages/change-request/merge-box/conditions';
import { conflictPlace } from '../../src/web/format';
import { CR_5 } from './fixtures/typed';

describe('where a conflict is', () => {
  it('names a cell by its address', () => {
    expect(conflictPlace({ sheet: 'Assumptions', location: 'B13' })).toBe('Assumptions!B13');
  });

  it('never shows an item’s internal key', () => {
    expect(conflictPlace({ sheet: 'Rent', location: 'note:rent:1:2' })).toBe('Rent');
    expect(conflictPlace({ sheet: 'Model', location: 'name:Cap' })).toBe('Model');
  });

  it('names rows by their place', () => {
    expect(conflictPlace({ sheet: 'Rent Roll', location: 'Row 7' })).toBe('Rent Roll · Row 7');
  });
});

const merge = (conflicts: number): typeof CR_5.merge => ({ ...CR_5.merge, conflicts });

describe('how many conflicts with Main need a decision', () => {
  it('agrees in number', () => {
    expect(mainStatus(merge(1)).title).toBe('1 conflict with Main needs a decision');
    expect(mainStatus(merge(3)).title).toBe('3 conflicts with Main need a decision');
  });
});
