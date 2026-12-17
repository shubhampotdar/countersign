/**
 * The find bar on a phone (sixteenth web look, should 4): at 375 px its box shrank to about 8 px and
 * Close was cut off, as nothing wrapped. The box keeps a usable width, and the count and buttons
 * wrap to a second line where they do not fit beside it. (Measured in a real browser at 375 px by
 * the browser suite's clean path.)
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
});
