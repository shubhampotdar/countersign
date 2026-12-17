/**
 * A toggle button ("Show changes" on a conflict) looked the same pressed and not (fifteenth web
 * look, minor 9): a pressed button has its own look, a ghost one included, which the hover look
 * does not give back.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const css = readFileSync(path.join(__dirname, '../../src/web/styles/controls.css'), 'utf8');

/** The declarations of the rules whose selector list includes `selector`. */
function declarationsFor(selector: string): string {
  let found = '';
  for (const match of css.replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
    if (
      match[1]
        .split(',')
        .map((s) => s.trim())
        .includes(selector)
    )
      found += match[2];
  }
  return found;
}

describe('a pressed toggle button', () => {
  it('has a background and border of its own, a ghost one too', () => {
    const pressed = declarationsFor(".btn[aria-pressed='true']");
    expect(pressed).toMatch(/background:/);
    expect(pressed).toMatch(/border-color:/);
    expect(declarationsFor(".btn.ghost[aria-pressed='true']")).toMatch(/background:/);
  });

  it('comes after the ghost rules, so it is not undone by them', () => {
    expect(css.lastIndexOf(".btn.ghost[aria-pressed='true']")).toBeGreaterThan(
      css.lastIndexOf('.btn.ghost:hover'),
    );
  });
});
