/**
 * Rules that a broader rule silently undid. The top bar's links and focus ring are white for the
 * dark bar, which made the person menu's links (on white) and their ring white on white; a ghost
 * button's "no shadow" took away its focus ring, every dialog's Close included; a held button
 * faded to half its colour, so "Checking the merged file…" could not be read. Each is checked here
 * by the selector that must win; the browser suite measures them as drawn.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const read = (file: string): string =>
  readFileSync(path.join(__dirname, '../../src/web/styles', file), 'utf8');

/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(css: string, selector: string): string {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s*');
  return new RegExp(`(^|\\})\\s*${escaped}\\s*\\{([^}]*)\\}`, 'm').exec(css)?.[2] ?? '';
}

describe('the person menu, inside the dark top bar', () => {
  const css = read('user-switcher.css');

  it('its links take the menu’s text colour, by a selector stronger than `.topbar a`', () => {
    expect(rule(css, '.topbar .menu a,\n.topbar .menu .menu-item')).toMatch(
      /color:\s*var\(--text\)/,
    );
  });

  it('its focus ring is the page’s, not the bar’s white one', () => {
    expect(rule(css, '.topbar .menu :focus-visible')).toMatch(
      /outline-color:\s*var\(--focus-color\)/,
    );
  });
});

describe('buttons', () => {
  const css = read('controls.css');

  it('a ghost button shows the focus ring, after the rule that takes its shadow away', () => {
    const ghost = css.indexOf('.btn.ghost {');
    const ring = css.indexOf('.btn.ghost:focus-visible');
    expect(ghost).toBeGreaterThan(-1);
    expect(ring).toBeGreaterThan(ghost);
    expect(rule(css, '.btn.ghost:focus-visible')).toMatch(/box-shadow:\s*var\(--focus-ring\)/);
  });

  it('a held button is not faded (its label stays readable) and keeps its focus ring', () => {
    const held = rule(css, ".btn[aria-disabled='true']");
    expect(held).not.toMatch(/opacity/);
    expect(held).toMatch(/color:\s*var\(--muted\)/);
    expect(rule(css, ".btn[aria-disabled='true']:focus-visible")).toMatch(
      /box-shadow:\s*var\(--focus-ring\)/,
    );
    // after every coloured kind, so a held Merge is held-looking too
    expect(css.lastIndexOf(".btn[aria-disabled='true'] {")).toBeGreaterThan(
      css.indexOf('.btn.merge {'),
    );
  });
});

describe('row options held while a value is cut short', () => {
  const css = read('conflicts.css');

  it.each(['.replace-side'])(
    '%s looks held, not active, and does not light up on hover',
    (option) => {
      const held = rule(
        css,
        `${option}[aria-disabled='true'],\n${option}[aria-disabled='true']:hover`,
      );
      expect(held).toMatch(/cursor:\s*not-allowed/);
      expect(held).toMatch(/background:\s*var\(--surface-sunken\)/);
      expect(held).toMatch(/border-color:\s*var\(--border\)/);
      expect(held).toMatch(/color:\s*var\(--muted\)/);
      // after the rules for an option as it is, and for one hovered
      expect(css.indexOf(`${option}[aria-disabled='true'],`)).toBeGreaterThan(
        css.indexOf(`${option} {`),
      );
    },
  );
});

describe('a Word table cell (fourteenth web look, minor 9)', () => {
  it('keeps its paragraphs, and a nested table’s rows, on lines of their own', () => {
    // the engine joins a cell's paragraphs with line breaks; collapsed, they ran together
    expect(rule(read('documents.css'), '.doc-table td')).toMatch(/white-space:\s*pre-line/);
  });
});

describe('the merge page’s footer, kept in view at the bottom', () => {
  it('never covers a control brought into view beneath it (tabbed to, or scrolled to)', () => {
    const css = read('conflicts.css');
    // the footer is sticky and up to min(40vh, 22rem) tall, 12px off the bottom: the page leaves
    // that much clear whenever it scrolls something into view, so an option lower on the page
    // is not hidden behind it (WCAG 2.4.11, focus not obscured)
    expect(rule(css, '.merge-footer')).toMatch(/max-height:\s*min\(40vh, 22rem\)/);
    expect(rule(css, 'html:has(.merge-footer)')).toMatch(
      /scroll-padding-bottom:\s*calc\(min\(40vh, 22rem\) \+ 12px\)/,
    );
  });
});

describe('an option naming where a paragraph would go (should 6)', () => {
  it('wraps its words within the card, rather than widening the page', () => {
    // a button keeps its words on one line; two paragraphs quoted would scroll a tablet sideways
    const placed = rule(read('conflicts.css'), '.btn.cf-placed');
    expect(placed).toMatch(/white-space:\s*normal/);
    expect(placed).toMatch(/max-width:\s*100%/);
  });
});
