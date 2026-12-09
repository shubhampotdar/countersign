/**
 * Settings come from COUNTERSIGN_* variables, each checked; a bad value stops
 * the server with a message naming the variable and never repeating its
 * value. Every setting is documented in docs/configuration.md and
 * .env.example.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { ConfigError, loadConfig, SETTING_NAMES, unknownSettings } from '../../src/server/config';

const CWD = '/srv/countersign';

function attempt(): unknown {
  return loadConfig({ COUNTERSIGN_PORT: 'hunter2', COUNTERSIGN_LOG_LEVEL: 'loud' }, CWD);
}

describe('configuration', () => {
  it('has a default for every setting', () => {
    expect(loadConfig({}, CWD)).toEqual({
      dataDir: path.resolve(CWD, 'data'),
      databaseFile: path.resolve(CWD, 'data', 'countersign.db'),
      blobDir: path.resolve(CWD, 'data', 'blobs'),
      port: 4300,
      host: undefined,
      logLevel: 'info',
      webDir: path.resolve(CWD, 'dist/web'),
      maxUploadBytes: 100 * 1024 * 1024,
    });
  });

  it('reads each setting, and PORT when COUNTERSIGN_PORT is not set', () => {
    const config = loadConfig(
      {
        COUNTERSIGN_DATA: '/var/lib/countersign',
        COUNTERSIGN_HOST: '127.0.0.1',
        COUNTERSIGN_LOG_LEVEL: 'warn',
        COUNTERSIGN_DIST: 'build',
        COUNTERSIGN_MAX_UPLOAD_MB: '20',
        PORT: '8080',
      },
      CWD,
    );
    expect(config).toMatchObject({
      dataDir: '/var/lib/countersign',
      host: '127.0.0.1',
      logLevel: 'warn',
      webDir: path.resolve(CWD, 'build'),
      maxUploadBytes: 20 * 1024 * 1024,
      port: 8080,
    });
    expect(loadConfig({ COUNTERSIGN_PORT: '4400', PORT: '8080' }, CWD).port).toBe(4400);
  });

  it('treats an empty variable as unset', () => {
    expect(loadConfig({ COUNTERSIGN_PORT: '', COUNTERSIGN_LOG_LEVEL: '' }, CWD)).toMatchObject({
      port: 4300,
      logLevel: 'info',
    });
  });

  it('refuses a bad value, naming the variable but not its value', () => {
    expect(attempt).toThrow(ConfigError);
    expect(attempt).toThrow(
      'The server cannot start: COUNTERSIGN_PORT must be a port number from 1 to 65535. COUNTERSIGN_LOG_LEVEL must be one of debug, info, warn, error. See docs/configuration.md.',
    );
    expect(attempt).not.toThrow(/hunter2|loud/);
    expect(() => loadConfig({ COUNTERSIGN_PORT: '70000' }, CWD)).toThrow(/COUNTERSIGN_PORT/);
    expect(() => loadConfig({ COUNTERSIGN_MAX_UPLOAD_MB: '0' }, CWD)).toThrow(
      'COUNTERSIGN_MAX_UPLOAD_MB must be at least 1.',
    );
  });

  it('points out a COUNTERSIGN_ variable that is not a setting', () => {
    expect(
      unknownSettings({ COUNTERSIGN_PROT: '4300', COUNTERSIGN_PORT: '4300', HOME: '/' }),
    ).toEqual(['COUNTERSIGN_PROT']);
  });

  it('documents every setting in docs/configuration.md and .env.example', () => {
    const docs = readFileSync('docs/configuration.md', 'utf8');
    const example = readFileSync('.env.example', 'utf8');
    for (const name of SETTING_NAMES) {
      expect(docs, name).toContain(`\`${name}\``);
      expect(example, name).toMatch(new RegExp(`^#? ?${name}=`, 'm'));
    }
  });
});
