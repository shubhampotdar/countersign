/**
 * The packaging (D25), checked without Docker, which is not on every machine
 * this runs on: the image, the compose file and the workflows agree with the
 * rest of the repository.
 */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { SETTING_NAMES } from '../../src/server/config';

const root = path.resolve(import.meta.dirname, '../..');
const read = (file: string) => readFileSync(path.join(root, file), 'utf8');

const dockerfile = read('Dockerfile');
const compose = read('docker-compose.yml');
const lock = JSON.parse(read('package-lock.json')) as {
  packages: Record<string, { version: string }>;
};

/** The settings a file names. */
const settingsIn = (text: string) => [...new Set(text.match(/COUNTERSIGN_[A-Z_]+/g) ?? [])];

describe('the image', () => {
  it('runs on the Node the project is built with', () => {
    const major = read('.nvmrc').trim();
    expect(dockerfile).toMatch(new RegExp(`^ARG NODE_IMAGE=node:${major}-`, 'm'));
  });

  it('installs each package the bundle leaves out, at the locked version', () => {
    const external = /external: \[([^\]]*)\]/.exec(read('scripts/build.ts'))?.[1] ?? '';
    const names = [...external.matchAll(/'([^']+)'/g)].map((m) => m[1]);
    expect(names).toEqual(['piscina']);
    for (const name of names)
      expect(dockerfile).toContain(`${name}@${lock.packages[`node_modules/${name}`].version}`);
  });

  it('runs the built server as an unprivileged user, with one volume and a health check', () => {
    const run = dockerfile.slice(dockerfile.lastIndexOf('\nFROM '));
    expect(run).toMatch(/^USER node$/m);
    expect(run).toMatch(/^VOLUME \["\/data"\]$/m);
    expect(run).toMatch(/^ENV [\s\S]*COUNTERSIGN_DATA=\/data/m);
    expect(run).toMatch(/^HEALTHCHECK [\s\S]*\/healthz/m);
    expect(run).toMatch(/^CMD \["node", "\/app\/dist\/server\/countersign\.js", "serve"\]$/m);
    // the run stage takes only what was built, never the source or a data folder
    expect(run).not.toMatch(/^COPY \. /m);
    expect(read('.dockerignore').split('\n')).toEqual(
      expect.arrayContaining(['data', 'node_modules', '.env', '.git']),
    );
  });

  it('and the compose file name only settings the server knows, with the image’s data folder', () => {
    for (const name of [...settingsIn(dockerfile), ...settingsIn(compose)])
      expect(SETTING_NAMES, name).toContain(name);
    expect(compose).toMatch(/COUNTERSIGN_DATA: \/data/);
    expect(compose).toMatch(/- countersign-data:\/data/);
    // reachable from this machine only, behind a reverse proxy
    expect(compose).toMatch(/- '127\.0\.0\.1:4300:4300'/);
  });
});

describe('the workflows', () => {
  const dir = path.join(root, '.github', 'workflows');
  const files = readdirSync(dir).filter((f) => /\.ya?ml$/.test(f));

  it('include CI and release', () => {
    expect(files.toSorted()).toEqual(['ci.yml', 'release.yml']);
  });

  it('run only when started by hand: Actions is locked on the account', () => {
    for (const file of files) {
      const text = readFileSync(path.join(dir, file), 'utf8');
      const on = /^on:\n((?: {2}.*\n|\n)*)/m.exec(text)?.[1] ?? '';
      const triggers = [...on.matchAll(/^ {2}(\w+):/gm)].map((m) => m[1]);
      expect(triggers, file).toEqual(['workflow_dispatch']);
      // and the block is the file's only `on:`
      expect(text.match(/^on:/gm), file).toHaveLength(1);
    }
  });
});
