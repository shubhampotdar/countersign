/**
 * On a phone (375 px) a row that never wraps squeezes its words to a sliver beside its buttons:
 * the "draft moved" banner's text was 3 px wide, with "See version 1" over the person's name, and
 * the formula bar's input was 22 px wide beside Apply, Insert row and Delete row. In the phone
 * block, banners and the formula bar wrap, and their words keep a width. (The browser suite
 * measures every banner it meets at 375, 768 and 1440 px.)
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

/** The rules inside the phone-width block of tablet.css. */
function phoneRules(): string {
  const css = readFileSync(path.join(__dirname, '../../src/web/styles/tablet.css'), 'utf8');
  const start = css.indexOf('@media (max-width: 640px)');
  expect(start).toBeGreaterThan(-1);
  return css.slice(start).replace(/\/\*[\s\S]*?\*\//g, '');
}

/** The declarations of the first rule whose selector list includes `selector`. */
function declarationsFor(css: string, selector: string): string {
  for (const match of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
    const selectors = match[1].split(',').map((s) => s.trim());
    if (selectors.includes(selector)) return match[2];
  }
  return '';
}

describe('on a phone', () => {
  it('a banner wraps: its buttons go under its words', () => {
    expect(declarationsFor(phoneRules(), '.banner')).toMatch(/flex-wrap:\s*wrap/);
  });

  it('a banner’s words keep a width, so its buttons wrap rather than squeeze them', () => {
    expect(declarationsFor(phoneRules(), '.banner > .grow')).toMatch(/flex-basis:\s*\d/);
  });

  it('the formula bar wraps, and its input takes a line of its own', () => {
    const css = phoneRules();
    expect(declarationsFor(css, '.formula-bar')).toMatch(/flex-wrap:\s*wrap/);
    expect(declarationsFor(css, '.formula-bar .input')).toMatch(/flex-basis:\s*100%/);
  });
});
