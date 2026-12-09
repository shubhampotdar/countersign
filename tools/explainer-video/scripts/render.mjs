/**
 * Renders the picture: opens scene/scene.html with work/timeline.json in headless Chrome, draws every
 * frame with window.seek(t) and pipes the frames to ffmpeg (H.264). seek(t) is a pure function of time,
 * so several workers can each render a range of frames in parallel and the joined result is the same
 * frame for frame.
 *
 *   node scripts/render.mjs [--workers 6] [--out work/video.mp4] [--no-captions]
 *   node scripts/render.mjs --stills 12.5,40 [--out-dir work/stills]     single frames as PNG
 */
import { spawn } from 'node:child_process';
import { mkdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import {
  CHROME,
  FFMPEG,
  VIDEO,
  WORK,
  loadPuppeteer,
  readJson,
  requireTools,
} from './lib/config.mjs';
import { KIND } from './storyboard.mjs';

const CRF = 18; // H.264 quality: visually lossless for screen footage
const FRAME_JPEG_QUALITY = 93; // frames travel to ffmpeg as JPEG, which is much faster than PNG
const PROGRESS_EVERY = 600; // frames
const MAX_WORKERS = 6; // each worker is a Chrome plus an encoder; more stops helping

const { values: opt } = parseArgs({
  options: {
    workers: {
      type: 'string',
      default: String(Math.max(2, Math.min(MAX_WORKERS, os.cpus().length - 2))),
    },
    out: { type: 'string', default: path.join(WORK, 'video.mp4') },
    'no-captions': { type: 'boolean', default: false },
    stills: { type: 'string' },
    'out-dir': { type: 'string', default: path.join(WORK, 'stills') },
  },
});
const T = readJson(path.join(WORK, 'timeline.json'));
const totalFrames = Math.round(T.duration * T.fps);

async function openScene(browser) {
  const page = await browser.newPage();
  await page.setViewport({ width: T.W, height: T.H, deviceScaleFactor: 1 });
  page.on('pageerror', (e) => console.error('scene error:', e.message));
  await page.goto(pathToFileURL(path.join(VIDEO, 'scene/scene.html')).href, { waitUntil: 'load' });
  const imgBase = `${pathToFileURL(path.join(WORK, 'capture')).href}/`;
  await page.evaluate(
    async (tl, kinds, base, noCaptions) => {
      window.__noCaptions = noCaptions;
      await window.init(tl, kinds, base);
    },
    T,
    KIND,
    imgBase,
    opt['no-captions'],
  );
  return page;
}

const launch = () =>
  loadPuppeteer().launch({
    executablePath: CHROME,
    headless: true,
    // the scene loads the screenshots from file:// URLs
    args: ['--allow-file-access-from-files', '--hide-scrollbars', '--force-color-profile=srgb'],
  });

async function renderRange(from, to, file, worker) {
  const browser = await launch();
  const page = await openScene(browser);
  const ff = spawn(
    FFMPEG,
    [
      ...[
        '-y',
        '-loglevel',
        'error',
        '-f',
        'image2pipe',
        '-framerate',
        String(T.fps),
        '-c:v',
        'mjpeg',
        '-i',
        '-',
      ],
      ...['-c:v', 'libx264', '-preset', 'medium', '-crf', String(CRF), '-pix_fmt', 'yuv420p'],
      ...['-r', String(T.fps), '-movflags', '+faststart', file],
    ],
    { stdio: ['pipe', 'inherit', 'inherit'] },
  );
  const done = new Promise((res, rej) =>
    ff.on('exit', (c) => (c === 0 ? res() : rej(new Error(`ffmpeg exit ${c}`)))),
  );
  const t0 = Date.now();
  for (let f = from; f < to; f++) {
    await page.evaluate((t) => window.seek(t), f / T.fps);
    const buf = await page.screenshot({
      type: 'jpeg',
      quality: FRAME_JPEG_QUALITY,
      optimizeForSpeed: true,
    });
    if (!ff.stdin.write(buf)) await new Promise((r) => ff.stdin.once('drain', r));
    if ((f - from) % PROGRESS_EVERY === 0) {
      const fps = (f - from) / ((Date.now() - t0) / 1000 + 1e-9);
      console.log(`  worker ${worker}: frame ${f - from}/${to - from} (${fps.toFixed(1)} fps)`);
    }
  }
  ff.stdin.end();
  await done;
  await browser.close();
}

async function stills(times) {
  mkdirSync(opt['out-dir'], { recursive: true });
  const browser = await launch();
  const page = await openScene(browser);
  for (const t of times) {
    const f = Math.round(t * T.fps);
    await page.evaluate((x) => window.seek(x), f / T.fps);
    await page.screenshot({
      path: path.join(opt['out-dir'], `t${String(f).padStart(5, '0')}.png`),
    });
  }
  await browser.close();
  console.log(`${times.length} stills in ${path.relative(VIDEO, opt['out-dir'])}`);
}

async function main() {
  requireTools(opt.stills ? ['chrome', 'puppeteer'] : ['chrome', 'puppeteer', 'ffmpeg']);
  if (opt.stills) return stills(opt.stills.split(',').map(Number));
  const workers = Number(opt.workers);
  const tmp = path.join(WORK, 'segments');
  rmSync(tmp, { recursive: true, force: true });
  mkdirSync(tmp, { recursive: true });
  const per = Math.ceil(totalFrames / workers);
  const jobs = [];
  for (let i = 0; i < workers; i++) {
    const from = i * per;
    const to = Math.min(totalFrames, (i + 1) * per);
    if (from < to) jobs.push({ from, to, file: path.join(tmp, `seg${i}.mp4`), i });
  }
  const captions = opt['no-captions'] ? ', no captions' : '';
  console.log(
    `rendering ${totalFrames} frames (${T.duration.toFixed(2)} s) with ${jobs.length} workers${captions}`,
  );
  const t0 = Date.now();
  await Promise.all(jobs.map((j) => renderRange(j.from, j.to, j.file, j.i)));
  const list = jobs.map((j) => `file '${j.file.replace(/'/g, "'\\''")}'`).join('\n');
  writeFileSync(path.join(tmp, 'list.txt'), list);
  await new Promise((res, rej) =>
    spawn(
      FFMPEG,
      [
        ...[
          '-y',
          '-loglevel',
          'error',
          '-f',
          'concat',
          '-safe',
          '0',
          '-i',
          path.join(tmp, 'list.txt'),
        ],
        ...['-c', 'copy', '-movflags', '+faststart', opt.out],
      ],
      { stdio: 'inherit' },
    ).on('exit', (c) => (c === 0 ? res() : rej(new Error('concat failed')))),
  );
  console.log(
    `video: ${path.relative(VIDEO, opt.out)} in ${((Date.now() - t0) / 1000).toFixed(0)} s`,
  );
}

await main();
process.exit(0); // a closed puppeteer browser can keep the event loop alive for minutes
