/**
 * Write the tables the documents take from the code: who may do what
 * (docs/security.md). With `--check`, write nothing and fail when stale.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { root } from './docs/openapi-file';
import { SECURITY_DOC, securityDocText } from './docs/policy-table';

const file = path.join(root(), SECURITY_DOC);
const text = await securityDocText();
if (process.argv.includes('--check')) {
  if (readFileSync(file, 'utf8') !== text) {
    console.error(`${SECURITY_DOC} is stale. Run npm run docs:tables and commit the result.`);
    process.exit(1);
  }
  console.log(`${SECURITY_DOC} is up to date.`);
} else {
  writeFileSync(file, text);
  console.log(`Wrote the policy table in ${SECURITY_DOC}.`);
}
