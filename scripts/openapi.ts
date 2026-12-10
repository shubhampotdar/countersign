/**
 * Write the OpenAPI document generated from the contract to
 * docs/api/openapi.json (D10). With `--check`, write nothing and fail when
 * the copy there is stale. tests/server/openapi.test.ts checks the same.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { openApiText, OPENAPI_PATH, root } from './docs/openapi-file';

const file = path.join(root(), OPENAPI_PATH);
const text = await openApiText();

if (process.argv.includes('--check')) {
  let current = '';
  try {
    current = readFileSync(file, 'utf8');
  } catch {
    // missing counts as stale
  }
  if (current !== text) {
    console.error(`${OPENAPI_PATH} is stale. Run npm run openapi and commit the result.`);
    process.exit(1);
  }
  console.log(`${OPENAPI_PATH} is up to date.`);
} else {
  writeFileSync(file, text);
  console.log(`Wrote ${OPENAPI_PATH}.`);
}
