/**
 * Settings shared by every step: where things are, which port the private app copy uses, and which
 * external tools to call. Each setting can be overridden from the environment or from `.env` in this folder
 * (KEY=value lines, not committed; see `env.example`; a leading ~/ means the home folder). Values already
 * in the environment win.
 */
import { spawnSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
export const WORK = path.join(VIDEO, 'work');

loadDotEnv(path.join(VIDEO, '.env'));
const env = process.env;

/** The Countersign app the video films: the repository root. It is copied into work/app and never written to. */
export const APP_DIR = path.resolve(VIDEO, env.APP_DIR ?? '../..');

/**
 * Port of the private copy of the app. The app's own default (4300) is refused: recording approves
 * and merges change requests, so it must never run against an instance someone else is using.
 */
const APP_DEFAULT_PORT = 4300;
export const PORT = Number(env.VIDEO_PORT ?? 4320);
/** The server listens on 127.0.0.1; pages, API calls and the cookie all use that one address. */
export const BASE = `http://127.0.0.1:${PORT}`;
if (PORT === APP_DEFAULT_PORT) {
  throw new Error(`VIDEO_PORT must not be ${APP_DEFAULT_PORT}, the app's own default port.`);
}

const DEFAULT_CHROME = {
  darwin: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  linux: '/usr/bin/google-chrome',
  win32: 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
};
export const CHROME = env.CHROME_PATH ?? DEFAULT_CHROME[process.platform] ?? 'google-chrome';
export const FFMPEG = env.FFMPEG ?? 'ffmpeg';

/**
 * VOICE=kokoro synthesizes the narration with Kokoro and writes both videos. VOICE=none skips the voice:
 * the timeline is built from the committed voice-timing.json and only the captions-only video is written.
 */
export const VOICE = env.VOICE ?? 'kokoro';
if (!['kokoro', 'none'].includes(VOICE))
  throw new Error(`VOICE must be "kokoro" or "none", not "${VOICE}".`);
export const NARRATED = VOICE !== 'none';
/** Kokoro's narrate.py (see README: "The voice") and the Python that has its dependencies. */
export const KOKORO_NARRATE = env.KOKORO_NARRATE ? path.resolve(VIDEO, env.KOKORO_NARRATE) : null;
export const KOKORO_PYTHON =
  env.KOKORO_PYTHON ??
  (KOKORO_NARRATE ? path.join(path.dirname(KOKORO_NARRATE), '.venv/bin/python') : null);

/** Font for the timestamps on the contact sheets (any TrueType file). */
const DEFAULT_FONT = {
  darwin: '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
  linux: '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
};
export const CHECK_FONT = env.CHECK_FONT ?? DEFAULT_FONT[process.platform] ?? null;

/** Line and word timings of the voice. Committed, so VOICE=none can rebuild the video without Kokoro. */
export const VOICE_TIMING = path.join(VIDEO, 'voice-timing.json');
export const OUTPUT = {
  narrated: path.join(VIDEO, 'countersign-explainer.mp4'),
  captionsOnly: path.join(VIDEO, 'countersign-explainer-captions-only.mp4'),
};

/** puppeteer-core comes from the app's own dependencies; this folder has none at run time. */
export function loadPuppeteer() {
  const require = createRequire(path.join(APP_DIR, 'package.json'));
  return require('puppeteer-core');
}

export const readJson = (file) => JSON.parse(readFileSync(file, 'utf8'));

/** Voice timings, after making sure they belong to the current narration.json. */
export function readVoiceTiming() {
  if (!existsSync(VOICE_TIMING)) {
    throw new Error(
      'voice-timing.json is missing. Run the voice step with VOICE=kokoro to create it.',
    );
  }
  const timing = readJson(VOICE_TIMING);
  const narration = readJson(path.join(VIDEO, 'narration.json'));
  const stale = narration.lines.filter(
    (l, i) => timing.lines[i]?.id !== l.id || timing.lines[i]?.text !== l.text,
  );
  if (stale.length || timing.lines.length !== narration.lines.length) {
    const ids = stale.map((l) => l.id).join(', ') || '(line count)';
    throw new Error(
      `voice-timing.json does not match narration.json (${ids}). Re-run the voice step with VOICE=kokoro.`,
    );
  }
  return timing;
}

// ------------------------------------------------------------------ checking the tools a step needs
const runs = (cmd, args) => {
  const r = spawnSync(cmd, args, { stdio: 'ignore' });
  return !r.error && r.status === 0;
};

const TOOLS = {
  app: () =>
    existsSync(path.join(APP_DIR, 'package.json')) && existsSync(path.join(APP_DIR, 'node_modules'))
      ? null
      : `The app is not at ${APP_DIR}, or its dependencies are not installed. Set APP_DIR, or run npm install there.`,
  rsync: () =>
    runs('rsync', ['--version']) ? null : 'rsync is not installed (used to copy the app).',
  chrome: () =>
    existsSync(CHROME) || runs(CHROME, ['--version'])
      ? null
      : `Google Chrome not found at "${CHROME}". Set CHROME_PATH to a Chrome or Chromium binary.`,
  puppeteer: () => {
    try {
      loadPuppeteer();
      return null;
    } catch {
      return `puppeteer-core is not installed in ${APP_DIR}/node_modules. Run npm install there.`;
    }
  },
  ffmpeg: () =>
    runs(FFMPEG, ['-version'])
      ? null
      : `ffmpeg not found ("${FFMPEG}"). Install it, or set FFMPEG to the binary's path.`,
  kokoro: () => {
    if (!NARRATED) return null;
    if (!KOKORO_NARRATE || !existsSync(KOKORO_NARRATE)) {
      return 'KOKORO_NARRATE is not set to an existing narrate.py. Set it (README: "The voice"), or use VOICE=none for the captions-only video.';
    }
    return existsSync(KOKORO_PYTHON)
      ? null
      : `No Python at ${KOKORO_PYTHON} for Kokoro. Set KOKORO_PYTHON to the interpreter that has its dependencies.`;
  },
  font: () =>
    CHECK_FONT && existsSync(CHECK_FONT)
      ? null
      : 'No font for contact-sheet timestamps. Set CHECK_FONT to a .ttf file.',
};

/** Throws one message listing every missing tool, so a run fails before it starts, not halfway. */
export function requireTools(names) {
  const problems = [...new Set(names)].map((n) => TOOLS[n]()).filter(Boolean);
  if (problems.length) {
    throw new Error(`Missing tools:\n${problems.map((p) => `  - ${p}`).join('\n')}`);
  }
}

function loadDotEnv(file) {
  if (!existsSync(file)) return;
  for (const line of readFileSync(file, 'utf8').split('\n')) {
    const m = /^\s*([A-Z_][A-Z0-9_]*)\s*=\s*(.*?)\s*$/.exec(line);
    if (m && process.env[m[1]] === undefined) {
      const value = m[2].replace(/^(['"])(.*)\1$/, '$2'); // strip quotes
      process.env[m[1]] = value.replace(/^~(?=\/)/, os.homedir());
    }
  }
}
