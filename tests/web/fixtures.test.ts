/**
 * Every saved response passes its endpoint's response schema. The tests import fixtures as plain
 * JSON, so a fixture saved before the contract gained a field would otherwise compile and pass
 * untyped; here it fails, and `fixtures/save.ts` saves it again.
 */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { FIXTURES } from './fixtures/list';

describe('the saved server responses', () => {
  it.each(FIXTURES)('$file matches the response schema of GET $path', ({ file, endpoint }) => {
    const { response } = endpoint;
    if (response === 'file') throw new Error(`${file} stands for a download, not JSON`);
    const json: unknown = JSON.parse(
      readFileSync(new URL(file, new URL('./fixtures/', import.meta.url)), 'utf8'),
    );
    const parsed = response.safeParse(json);
    const issues = parsed.success
      ? []
      : parsed.error.issues.map((issue) => `${issue.path.join('.')}: ${issue.message}`);
    expect(issues).toEqual([]);
  });
});
