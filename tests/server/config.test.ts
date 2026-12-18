/**
 * Settings come from COUNTERSIGN_* variables, each checked; a bad value stops
 * the server with a message naming the variable and never repeating its
 * value. Every setting is documented in docs/configuration.md and
 * .env.example.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import {
  appOrigin,
  ConfigError,
  LIMIT_SETTING_NAMES,
  loadConfig,
  SETTING_NAMES,
  unknownSettings,
  workersFor,
} from '../../src/server/config';

const DAY_MS = 24 * 60 * 60 * 1000;
const MB = 1024 * 1024;
const CWD = '/srv/countersign';

function attempt(): unknown {
  return loadConfig({ COUNTERSIGN_PORT: 'hunter2', COUNTERSIGN_LOG_LEVEL: 'loud' }, CWD);
}

const at = (host: string, baseUrl?: string) => appOrigin({ host, port: 4300, baseUrl });

describe('configuration', () => {
  it('points links at the base URL, or else at the address the server listens on', () => {
    expect(at('127.0.0.1')).toBe('http://127.0.0.1:4300');
    expect(at('0.0.0.0')).toBe('http://127.0.0.1:4300');
    expect(at('::')).toBe('http://[::1]:4300');
    expect(at('fd00::5')).toBe('http://[fd00::5]:4300');
    expect(at('localhost')).toBe('http://localhost:4300');
    expect(at('0.0.0.0', 'https://cs.example.com')).toBe('https://cs.example.com');
  });

  it('has a default for every setting', () => {
    const GB = 1024 * MB;
    expect(loadConfig({}, CWD, 16 * GB)).toEqual({
      dataDir: path.resolve(CWD, 'data'),
      databaseFile: path.resolve(CWD, 'data', 'countersign.db'),
      blobDir: path.resolve(CWD, 'data', 'blobs'),
      port: 4300,
      host: '127.0.0.1',
      logLevel: 'info',
      webDir: path.resolve(CWD, 'dist/web'),
      maxUploadBytes: 100 * 1024 * 1024,
      baseUrl: undefined,
      trustProxy: 0,
      sessionIdleMs: 14 * DAY_MS,
      sessionMaxMs: 30 * DAY_MS,
      demo: false,
      limits: DEFAULT_LIMITS,
      // half of 16 GB, in workers of 1.75 GB each: 1.5 GB for the engine, 256 MB of parsed files
      workers: 4,
      taskTimeoutMs: 120_000,
      taskQueue: 64,
      tasksPerPerson: 4,
      workspacesPerPerson: 20,
      email: null,
      webhooksAllowPrivate: false,
      cacheBytes: 256 * MB,
      modelCacheBytes: 256 * MB,
      workerHeapMb: 1536,
      shutdownMs: 30_000,
    });
  });

  it('runs as many workers as fit in the memory it is given, and at least one', () => {
    const GB = 1024 * MB;
    // a worker may use 1.5 GB and its cache; by default the workers get half of the machine's memory
    expect(loadConfig({}, CWD, 4 * GB).workers).toBe(1);
    expect(loadConfig({}, CWD, 1 * GB).workers).toBe(1);
    expect(loadConfig({}, CWD, 64 * GB).workers).toBe(18);
    expect(loadConfig({ COUNTERSIGN_WORKER_MEMORY_MB: '6144' }, CWD, 64 * GB).workers).toBe(3);
    const noCache = loadConfig({ COUNTERSIGN_MODEL_CACHE_MB: '0' }, CWD, 64 * GB);
    expect(noCache).toMatchObject({ workers: 21, workerHeapMb: 1280 });
    expect(workersFor(1535)).toBe(1);
    expect(workersFor(3072)).toBe(2);
    expect(workersFor(3072, 256)).toBe(1);
  });

  it('reads every engine limit from its own setting, in MB for sizes', () => {
    const config = loadConfig(
      { COUNTERSIGN_LIMIT_CELLS: '1000', COUNTERSIGN_LIMIT_THEME_MB: '2' },
      CWD,
    );
    expect(config.limits).toEqual({ ...DEFAULT_LIMITS, cells: 1000, themeBytes: 2 * MB });
    expect(LIMIT_SETTING_NAMES.styledRows).toBe('COUNTERSIGN_LIMIT_STYLED_ROWS');
    expect(LIMIT_SETTING_NAMES.themeBytes).toBe('COUNTERSIGN_LIMIT_THEME_MB');
    expect(() => loadConfig({ COUNTERSIGN_LIMIT_CELLS: '0' }, CWD)).toThrow(
      'COUNTERSIGN_LIMIT_CELLS',
    );
  });

  it('reads the address, the proxies, the session lifetimes and the demo', () => {
    const config = loadConfig(
      {
        COUNTERSIGN_BASE_URL: 'https://countersign.example.com/',
        COUNTERSIGN_TRUST_PROXY: '1',
        COUNTERSIGN_SESSION_IDLE_DAYS: '2',
        COUNTERSIGN_SESSION_MAX_DAYS: '7',
        COUNTERSIGN_DEMO: 'true',
      },
      CWD,
    );
    expect(config).toMatchObject({
      // without the trailing slash, so links can be appended to it
      baseUrl: 'https://countersign.example.com',
      trustProxy: 1,
      sessionIdleMs: 2 * DAY_MS,
      sessionMaxMs: 7 * DAY_MS,
      demo: true,
    });
    expect(() => loadConfig({ COUNTERSIGN_BASE_URL: 'countersign.example.com' }, CWD)).toThrow(
      'COUNTERSIGN_BASE_URL must be a web address starting with http:// or https://.',
    );
    // kept as the origin a browser sends: scheme and host in lower case, no default port
    for (const [value, origin] of [
      ['HTTPS://Countersign.Example.com', 'https://countersign.example.com'],
      ['https://countersign.example.com:443/', 'https://countersign.example.com'],
      ['http://intranet:80', 'http://intranet'],
      ['http://intranet:8080/', 'http://intranet:8080'],
    ])
      expect(loadConfig({ COUNTERSIGN_BASE_URL: value }, CWD).baseUrl, value).toBe(origin);
    for (const value of [
      'https://a.example/?x=1',
      'https://a.example/#top',
      'https://example.com/countersign/',
      'https://ada:secret@a.example',
    ])
      expect(() => loadConfig({ COUNTERSIGN_BASE_URL: value }, CWD), value).toThrow(
        'COUNTERSIGN_BASE_URL must be the address alone, such as https://countersign.example.com, with no path, query, # or password; serving Countersign under a path is not supported.',
      );
    expect(() => loadConfig({ COUNTERSIGN_DEMO: 'yes' }, CWD)).toThrow(
      'COUNTERSIGN_DEMO must be true or false.',
    );
    expect(() =>
      loadConfig({ COUNTERSIGN_SESSION_IDLE_DAYS: '40', COUNTERSIGN_SESSION_MAX_DAYS: '30' }, CWD),
    ).toThrow('COUNTERSIGN_SESSION_IDLE_DAYS must not be more than COUNTERSIGN_SESSION_MAX_DAYS');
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

  it('names the variable that was actually set, and says what it must be in its own words', () => {
    expect(() => loadConfig({ PORT: 'abc' }, CWD)).toThrow(
      'The server cannot start: PORT must be a port number from 1 to 65535.',
    );
    expect(() => loadConfig({ COUNTERSIGN_MAX_UPLOAD_MB: '99999999999999999999999' }, CWD)).toThrow(
      'The server cannot start: COUNTERSIGN_MAX_UPLOAD_MB must be a whole number from 1 to 2048. See',
    );
    for (const host of ['not a host', 'http://example.com', 'a/b'])
      expect(() => loadConfig({ COUNTERSIGN_HOST: host }, CWD), host).toThrow(
        'COUNTERSIGN_HOST must be a host name or an IP address',
      );
    for (const host of ['127.0.0.1', '::1', 'localhost'])
      expect(loadConfig({ COUNTERSIGN_HOST: host }, CWD).host).toBe(host);
    // reachable from the network: the Host check needs the address people use
    for (const host of ['0.0.0.0', 'countersign.internal']) {
      expect(() => loadConfig({ COUNTERSIGN_HOST: host }, CWD), host).toThrow(
        `The server cannot start: COUNTERSIGN_HOST is ${host}, which other machines can reach, so set COUNTERSIGN_BASE_URL`,
      );
      const base = 'https://cs.example.com';
      expect(loadConfig({ COUNTERSIGN_HOST: host, COUNTERSIGN_BASE_URL: base }, CWD).host).toBe(
        host,
      );
    }
    expect(() => loadConfig({ COUNTERSIGN_DATA: '  ' }, CWD)).toThrow(
      'COUNTERSIGN_DATA must not be blank',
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

  it('gives in .env.example the engine’s own default for every limit on a file', () => {
    const example = readFileSync('.env.example', 'utf8');
    const listed = Object.fromEntries(
      [...example.matchAll(/^# (COUNTERSIGN_LIMIT_\w+)=(\d+)$/gm)].map((m) => [m[1], Number(m[2])]),
    );
    const defaults = Object.fromEntries(
      Object.entries(LIMIT_SETTING_NAMES).map(([code, name]) => {
        const value = DEFAULT_LIMITS[code as keyof typeof DEFAULT_LIMITS];
        return [name, name.endsWith('_MB') ? Math.max(1, Math.round(value / 2 ** 20)) : value];
      }),
    );
    expect(listed).toEqual(defaults);
  });
});
