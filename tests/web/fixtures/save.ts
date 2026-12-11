/**
 * Save the component tests' fixtures again from a freshly seeded demo server, signed in as Priya
 * (an editor in every sample workspace), so they carry whatever the contract added since.
 *   npx tsx tests/web/fixtures/save.ts http://127.0.0.1:4333
 * fixtures.test.ts parses every fixture with its endpoint's response schema, so a fixture left
 * behind by a contract change fails there instead of passing untyped.
 */
import { writeFileSync } from 'node:fs';
import { ACTING_AS_HEADER } from '../../../src/shared/api/common';
import { FIXTURES } from './list';

const base = process.argv[2];
if (!base) throw new Error('usage: save.ts <server origin>');

const signIn = await fetch(`${base}/api/demo/sign-in`, {
  method: 'POST',
  headers: { 'content-type': 'application/json' },
  body: JSON.stringify({ userId: 'priya' }),
});
const cookie = signIn.headers.get('set-cookie')?.split(';')[0];
if (!signIn.ok || !cookie) throw new Error(`demo sign-in failed: ${signIn.status}`);

for (const fixture of FIXTURES) {
  const res = await fetch(`${base}/api${fixture.path}`, {
    // the pages a tab reads name the person it acts as, as the app does (some refuse without it)
    headers: { cookie, [ACTING_AS_HEADER]: 'priya' },
  });
  if (!res.ok) throw new Error(`${fixture.path}: ${res.status}`);
  const file = new URL(fixture.file, import.meta.url);
  writeFileSync(file, `${JSON.stringify(await res.json(), null, 2)}\n`);
  console.log(`saved ${fixture.file} from ${fixture.path}`);
}
