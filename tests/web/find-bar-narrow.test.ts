/**
 * The find bar on a phone (sixteenth web look, should 4): at 375 px its box shrank to about 8 px and
 * Close was cut off, as nothing wrapped. The box keeps a usable width, and the count and buttons
 * wrap to a second line where they do not fit beside it.
 * Seventeenth look: at 375 px Close alone wrapped to a second line. The box now starts at its least
 * width, so everything fits on one line there, and the count and buttons wrap only together.
 * (Measured in a real browser at 375 px by the browser suite's clean path: one line, nothing cut.)
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const css = readFileSync(path.join(__dirname, '../../src/web/styles/change-kinds.css'), 'utf8');

/** The declarations of the rules whose selector is `selector`. */
function declarationsFor(selector: string): string {
  let found = '';
  for (const match of css.replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
    if (match[1].trim() === selector) found += match[2];
  }
  return found;
}

describe('the find bar on a narrow screen', () => {
  it('wraps rather than squeezing its box', () => {
    expect(declarationsFor('.find-bar')).toMatch(/flex-wrap:\s*wrap/);
  });

  it('keeps its box wide enough to type in', () => {
    const minWidth = /min-width:\s*([\d.]+)em/.exec(declarationsFor('.find-bar input'));
    expect(Number(minWidth?.[1])).toBeGreaterThanOrEqual(8);
  });

  it('starts its box no wider than its least width, so the buttons fit beside it on a phone', () => {
    // a flex line breaks by each item's starting width: a wider start pushed Close to a line of its own
    const rule = declarationsFor('.find-bar input');
    const basis = /flex:\s*1 1 ([\d.]+)em/.exec(rule);
    const least = /min-width:\s*([\d.]+)em/.exec(rule);
    expect(Number(basis?.[1])).toBeLessThanOrEqual(Number(least?.[1]));
  });

  it('keeps the count and its buttons together when they do wrap', () => {
    expect(declarationsFor('.find-steps')).toMatch(/display:\s*flex/);
    const bar = readFileSync(
      path.join(__dirname, '../../src/web/components/xlsx-diff/FindInSheet.tsx'),
      'utf8',
    );
    const steps = bar.slice(bar.indexOf('className="find-steps"'));
    for (const label of ['Previous match', 'Next match', 'Close find'])
      expect(steps).toContain(label);
  });
});
