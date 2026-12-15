// @vitest-environment jsdom
/**
 * A dialog's Cancel waits with its main button (a press meanwhile is ignored), but only the main
 * button says how the work went: two buttons saying "That did not go through." are heard twice.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs';
import path from 'node:path';
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { BusyButton } from '../../src/web/components/BusyButton';

const WEB = path.join(__dirname, '../../src/web');

function sources(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const at = path.join(dir, name);
    if (statSync(at).isDirectory()) return sources(at);
    return at.endsWith('.tsx') ? [at] : [];
  });
}

describe('a quiet busy button', () => {
  it('is held while busy but says nothing, at the start or the end', () => {
    const { rerender } = render(
      <BusyButton busy quiet>
        Cancel
      </BusyButton>,
    );
    const button = screen.getByRole('button', { name: 'Cancel' });
    expect(button.getAttribute('aria-disabled')).toBe('true');
    expect(screen.queryByRole('status')?.textContent ?? '').toBe('');
    rerender(
      <BusyButton busy={false} quiet>
        Cancel
      </BusyButton>,
    );
    expect(screen.queryByRole('status')?.textContent ?? '').toBe('');
  });
});

describe('every dialog says how its work went once', () => {
  it('no Cancel busy button announces', () => {
    const loud: string[] = [];
    for (const file of sources(WEB)) {
      const text = readFileSync(file, 'utf8');
      for (const m of text.matchAll(/<BusyButton\b([^>]*)>\s*Cancel\s*<\/BusyButton>/g))
        if (!/\bquiet\b/.test(m[1])) loud.push(path.relative(WEB, file));
    }
    expect(loud).toEqual([]);
  });
});
