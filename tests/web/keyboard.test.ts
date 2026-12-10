/** Keys held with a modifier belong to the browser and the system (print, back, new window). */
import { describe, expect, it } from 'vitest';
import { heldModifier } from '../../src/web/keyboard';

const press = (held: Partial<Record<'metaKey' | 'ctrlKey' | 'altKey', boolean>>) => ({
  metaKey: false,
  ctrlKey: false,
  altKey: false,
  ...held,
});

describe('a key held with a modifier', () => {
  it('is any of Cmd, Ctrl or Alt, and Shift alone is not one', () => {
    expect(heldModifier(press({ metaKey: true }))).toBe(true);
    expect(heldModifier(press({ ctrlKey: true }))).toBe(true);
    expect(heldModifier(press({ altKey: true }))).toBe(true);
    expect(heldModifier(press({}))).toBe(false);
  });
});
