/** The version the server reports is the one in package.json. */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { SERVER_VERSION } from '../../src/server/version';

describe('the server version', () => {
  it('is the version in package.json', () => {
    const pkg = JSON.parse(readFileSync('package.json', 'utf8')) as { version: string };
    expect(SERVER_VERSION).toBe(pkg.version);
  });
});
