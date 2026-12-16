/**
 * Every text colour the stylesheets set, against the background it sits on, meets WCAG AA:
 * 4.5:1 for text, 3:1 for icons. Colours are read from the tokens (tokens.css), so changing a
 * token re-checks every place that uses it.
 *
 * Where a rule sets a colour without a background, the background is taken from the rule it
 * refines (`.dot.quiet` from `.dot`); parts of the top bar sit on --brand; otherwise both page
 * grounds are tried (--surface and --bg). A rule whose refinements each set their own background
 * (`.file-ic.xlsx`) is measured through them. A person's avatar takes its colour from the page, so
 * it is measured against the colour the page sets. A rule for a control that cannot be used
 * (disabled) is not held to it, as WCAG allows.
 */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const STYLES = path.join(__dirname, '../../src/web/styles');
const TEXT_AA = 4.5;
const ICON_AA = 3;

type Rgba = [number, number, number, number];

// ---- colours ----

function parseColour(value: string): Rgba | null {
  const v = value.trim().toLowerCase();
  if (v === 'white' || v === '#fff') return [255, 255, 255, 1];
  if (v === 'black' || v === '#000') return [0, 0, 0, 1];
  const hex = /^#([0-9a-f]{6})$/.exec(v);
  if (hex) {
    const h = hex[1];
    return [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16)).concat(1) as Rgba;
  }
  const short = /^#([0-9a-f]{3})$/.exec(v);
  if (short) return parseColour(`#${[...short[1]].map((x) => x + x).join('')}`);
  const fn = /^rgba?\(([^)]*)\)$/.exec(v);
  if (fn) {
    const parts = fn[1]
      .split(/[\s,/]+/)
      .filter(Boolean)
      .map(Number);
    return [parts[0], parts[1], parts[2], parts[3] ?? 1];
  }
  return null;
}

/** `top` painted over an opaque `under`. */
function over(top: Rgba, under: Rgba): Rgba {
  const a = top[3];
  return [0, 1, 2].map((i) => top[i] * a + under[i] * (1 - a)).concat(1) as Rgba;
}

function luminance(c: Rgba): number {
  const [r, g, b] = c.slice(0, 3).map((v) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

export function contrast(fg: Rgba, bg: Rgba, ground: Rgba): number {
  const back = over(bg, ground);
  const front = over(fg, back);
  const [hi, lo] = [luminance(front), luminance(back)].toSorted((x, y) => y - x);
  return (hi + 0.05) / (lo + 0.05);
}

// ---- tokens ----

function readTokens(): Map<string, string> {
  const css = readFileSync(path.join(STYLES, 'tokens.css'), 'utf8');
  const root = /:root\s*\{([\s\S]*?)\n\}/.exec(css)?.[1] ?? '';
  const tokens = new Map<string, string>();
  for (const m of root.matchAll(/--([\w-]+):\s*([^;]+);/g)) tokens.set(m[1], m[2].trim());
  return tokens;
}

const TOKENS = readTokens();

/** A colour value as written in a rule (a token, a chain of tokens, or a literal), resolved. */
function resolve(value: string, seen = 0): Rgba | null {
  const v = value.replace(/!important/, '').trim();
  const token = /^var\(--([\w-]+)\)$/.exec(v);
  if (token) {
    const next = TOKENS.get(token[1]);
    return next === undefined || seen > 8 ? null : resolve(next, seen + 1);
  }
  return parseColour(v);
}

// ---- rules ----

interface Rule {
  file: string;
  selector: string;
  colour?: string;
  background?: string;
}

function readRules(): Rule[] {
  const rules: Rule[] = [];
  for (const file of readdirSync(STYLES).filter((f) => f.endsWith('.css') && f !== 'print.css')) {
    const css = readFileSync(path.join(STYLES, file), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');
    for (const m of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
      const body = m[2];
      const colour = /(?:^|[;\s])color:\s*([^;]+)/.exec(body)?.[1];
      const background = /(?:^|[;\s])background(?:-color)?:\s*([^;]+)/.exec(body)?.[1];
      for (const selector of m[1].split(',').map((s) => s.trim().replace(/\s+/g, ' ')))
        if (selector && !selector.startsWith('@') && !selector.startsWith('--'))
          rules.push({ file, selector, colour, background });
    }
  }
  return rules;
}

const RULES = readRules();

/** The selector a refinement refines: `.dot.quiet` → `.dot`; `.btn:hover` → `.btn`; null when none is left. */
function refined(selector: string): string | null {
  const shorter = selector.replace(/(?<=[\w)\]-])(\.[\w-]+|:[\w-]+(\([^)]*\))?|\[[^\]]*\])$/, '');
  return shorter === selector || shorter === '' ? null : shorter;
}

/** The nearest value of `prop` for `selector`: its own rules first, then the rules it refines. */
function nearest(selector: string, prop: 'colour' | 'background'): string | undefined {
  for (let s: string | null = selector; s !== null; s = refined(s)) {
    const found = RULES.filter((r) => r.selector === s && r[prop] !== undefined).at(-1);
    if (found) return found[prop];
  }
  return undefined;
}

const UNUSABLE = /:disabled|\[disabled\]|\[aria-disabled='true'\]|\.disabled\b/;
/** elements that hold only an icon: held to 3:1 */
const ICON = /\bsvg\b|icon|-ico\b|\.bmark\b|\.mb-ic\b/;
/** the top bar's parts, on its --brand ground; not the person menu it opens, on its own surface */
const ON_BRAND = /^\.(topbar(?! \.menu\b)|crumbs|bell|user-btn|demo-note)\b/;
/** set from the page (Avatar, ui.tsx): measured in its own test below */
const PAGE_SET = /^\.avatar\b|\.avatar$/;
const UNREADABLE = /^(inherit|currentcolor|transparent|none|initial|unset)$/i;
const SURFACE = resolve('var(--surface)') as Rgba;
const PAGE = resolve('var(--bg)') as Rgba;
const BRAND = resolve('var(--brand)') as Rgba;

/** Whether some rule refining `selector` sets a background of its own. */
function refinedWithBackground(selector: string): boolean {
  return RULES.some((r) => {
    if (r.background === undefined || r.selector === selector) return false;
    for (let s = refined(r.selector); s !== null; s = refined(s)) if (s === selector) return true;
    return false;
  });
}

interface Pair {
  where: string;
  ratio: number;
  needs: number;
}

function pairs(): Pair[] {
  const found: Pair[] = [];
  for (const rule of RULES) {
    if (UNUSABLE.test(rule.selector) || rule.selector.includes('::selection')) continue;
    if (PAGE_SET.test(rule.selector)) continue;
    if (rule.colour === undefined && rule.background === undefined) continue;
    const colourText = rule.colour ?? nearest(rule.selector, 'colour');
    const backText = rule.background ?? nearest(rule.selector, 'background');
    if (colourText === undefined || UNREADABLE.test(colourText.trim())) continue;
    const fg = resolve(colourText);
    if (fg === null) continue;
    const back =
      backText === undefined || UNREADABLE.test(backText.trim()) ? null : resolve(backText);
    // a background that is not one colour (a gradient, an image) cannot be measured here
    if (backText !== undefined && !UNREADABLE.test(backText.trim()) && back === null) continue;
    if (back === null && refinedWithBackground(rule.selector)) continue;
    const needs = ICON.test(rule.selector) ? ICON_AA : TEXT_AA;
    const ground = ON_BRAND.test(rule.selector) ? BRAND : SURFACE;
    const grounds =
      back === null ? (ON_BRAND.test(rule.selector) ? [BRAND] : [SURFACE, PAGE]) : [back];
    const ratio = Math.min(...grounds.map((g) => contrast(fg, g, ground)));
    found.push({
      where: `${rule.file} ${rule.selector}: ${colourText.trim()} on ${backText?.trim() ?? 'the page'}`,
      ratio,
      needs,
    });
  }
  return found;
}

describe('text and icon colours against their backgrounds', () => {
  const all = pairs();

  it('reads enough rules to mean something', () => {
    expect(all.length).toBeGreaterThan(150);
  });

  it('would find the pairs the review found', () => {
    const white = resolve('var(--on-brand)') as Rgba;
    expect(contrast(white, parseColour('#cdd2da') as Rgba, SURFACE)).toBeLessThan(TEXT_AA);
    expect(contrast(parseColour('#8a93a3') as Rgba, SURFACE, SURFACE)).toBeLessThan(TEXT_AA);
  });

  it('an avatar with no person known keeps its initials readable', () => {
    const source = readFileSync(path.join(__dirname, '../../src/web/components/ui.tsx'), 'utf8');
    const unknown = /UNKNOWN_AVATAR_COLOR = '([^']+)'/.exec(source)?.[1] ?? '';
    const back = resolve(unknown);
    expect(back).not.toBeNull();
    const white = resolve('var(--on-brand)') as Rgba;
    expect(contrast(white, back as Rgba, SURFACE)).toBeGreaterThanOrEqual(TEXT_AA);
  });

  it('meets AA everywhere', () => {
    const below = all
      .filter((p) => p.ratio < p.needs)
      .map((p) => `${p.ratio.toFixed(2)} < ${p.needs}  ${p.where}`);
    expect(below).toEqual([]);
  });
});

/**
 * Opacity fades text by an amount the colour pairs above cannot see: white at 75% on a hover fill,
 * a struck-through paragraph at 75%. Text is quieted with a token colour instead; opacity stays
 * only on what is not read (a disabled control, a separator).
 */
const OPACITY_ALLOWED = new Set(['.btn:disabled', ".btn[aria-disabled='true']", '.crumbs .sep']);

describe('text faded by opacity', () => {
  it('no rule fades text with opacity', () => {
    const faded: string[] = [];
    for (const file of readdirSync(STYLES).filter((f) => f.endsWith('.css') && f !== 'print.css')) {
      const css = readFileSync(path.join(STYLES, file), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');
      for (const m of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
        const value = /(?:^|[;\s])opacity:\s*([\d.]+)/.exec(m[2])?.[1];
        if (value === undefined || Number(value) >= 1) continue;
        const selectors = m[1].split(',').map((s) => s.trim().replace(/\s+/g, ' '));
        if (selectors.every((s) => OPACITY_ALLOWED.has(s))) continue;
        faded.push(`${file}: ${selectors.join(', ')} (opacity ${value})`);
      }
    }
    expect(faded).toEqual([]);
  });
});
