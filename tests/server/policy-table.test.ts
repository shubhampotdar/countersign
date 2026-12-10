/** The table of who may do what in docs/security.md is written from the policy, and current. */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { expect, it } from 'vitest';
import { root } from '../../scripts/docs/openapi-file';
import { SECURITY_DOC, securityDocText } from '../../scripts/docs/policy-table';
import { WORKSPACE_ACTIONS } from '../../src/server/auth/policy';

it('is current in docs/security.md: run npm run docs:tables after changing the policy', async () => {
  expect(readFileSync(path.join(root(), SECURITY_DOC), 'utf8') === (await securityDocText())).toBe(
    true,
  );
});

it('says, for each action, exactly the roles the policy allows', () => {
  const text = readFileSync(path.join(root(), SECURITY_DOC), 'utf8');
  const rows = text
    .split('\n')
    .filter((line) => /^\| `\w+`/.test(line))
    .map((line) => line.split('|').map((cell) => cell.trim()));
  const read = Object.fromEntries(
    rows.map((cells) => [
      cells[1].replaceAll('`', ''),
      ['owner', 'editor', 'reviewer', 'viewer'].filter((_, i) => cells[3 + i] === 'yes'),
    ]),
  );
  expect(read).toEqual(WORKSPACE_ACTIONS);
});
