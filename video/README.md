# Countersign explainer video

A narrated, captioned explainer of the Countersign proof of concept, built from real footage of the running app:
a script drives the app in Google Chrome with real clicks and typing, and every screen in the video is a
screenshot of what the app showed at that moment. The pointer, zooms, highlight boxes, captions and the
designed cards between chapters are drawn on top.

| File | What it is |
|---|---|
| `countersign-explainer.mp4` | narrated (local text-to-speech) + burned-in captions, 1920×1080, 30 fps, H.264 + AAC |
| `countersign-explainer-captions-only.mp4` | same picture and captions, silent AAC track |
| `script.md` | narration with timestamps and the shot list (generated) |
| `checks/` | contact sheets (a frame every 4 s) and `report.txt` (stream facts, levels, timing) |
| `narration.json` | the words: one entry per line, `text` = caption, `say` = how the voice should say it |

## The one command

```bash
cd video && node scripts/all.mjs
```

It takes about 15 minutes and needs nothing from the internet. It:

1. copies `../poc` into `work/app` (a frozen snapshot, so a build in progress in `poc/` cannot change mid-recording;
   `node_modules` is a symlink to `../poc/node_modules`) and builds its web app;
2. seeds a fresh copy of the demo data into `work/data` and starts that copy on **port 4320** (never 4300 or 4310);
3. adds two change requests the seed does not have, through the app's own API (`scripts/prepare.mjs`);
4. records every shot (`scripts/capture.mjs`), then stops the private server;
5. synthesizes the voice with Kokoro (the reel-studio skill's local `tts/`), writing `work/audio/`;
6. builds the timeline and `script.md`, renders the picture, mixes the sound, writes both MP4s, runs the checks.

`node scripts/all.mjs --no-snapshot` keeps the current `work/app`. `node scripts/all.mjs --from timeline`
re-renders without re-recording (after changing the storyboard, cards or narration timing; use `--from voice`
after changing words). Any `--from` at or before `capture` re-seeds, because recording approves and merges things.

## What each script does

| Script | Role |
|---|---|
| `scripts/app.mjs` | `snapshot` / `seed` / `start` / `stop` for the private copy of the app (port 4320, data in `work/data`) |
| `scripts/prepare.mjs` | creates **#10 "Q1 reforecast"** (workbook: an input change, a formula change, a deleted row, an inserted row; recalculated cells follow) and **#11 "Landlord comments"** (lease: deleted and inserted words, a new paragraph, a removed paragraph) with the app's editor endpoints; formats the new rent-roll row like its neighbours and uploads that as the next draft version |
| `scripts/capture.mjs` | the shot list as code: real clicks and typing in Chrome (puppeteer-core, 1440×810 at 2×), a full-page screenshot after each action, plus page coordinates of the click target, the zoom area and the highlight boxes; each step names its narration line |
| `scripts/storyboard.mjs` | cards (which lines they cover and their content), chapter names, the five kinds' colours (copied from the app's stylesheet) |
| `scripts/build-timeline.mjs` | places each step at its line's time (`at` = fraction of the line), resolves camera moves, pointer paths, highlights, captions (chunked from word timings) and chapter chips into `work/timeline.json`; writes `script.md` |
| `scene/scene.html` | draws any moment `t` of the video from the timeline (`window.seek(t)`, a pure function of time) |
| `scripts/render.mjs` | steps the scene frame by frame in headless Chrome in parallel workers, encodes H.264 (crf 18) with ffmpeg, joins the segments; `--stills a,b,c` renders single frames |
| `scripts/finish.mjs` | synthesizes a soft click for each pointer click, mixes it well under the voice, normalizes to −16 LUFS (two-pass), writes both MP4s |
| `scripts/check.mjs` | stream facts, contact sheets, per-line voice levels, timing checks → `checks/` |

Tools used, all local: Google Chrome, `puppeteer-core` and `jszip` from `../poc/node_modules`, ffmpeg from
`~/.claude/skills/reel-studio/node_modules/ffmpeg-static`, Kokoro TTS (voice `af_heart`) from
`~/.claude/skills/reel-studio/tts`. No network calls, no stock assets, no music.

## Changing it

- **Words**: edit `narration.json`, run `node scripts/all.mjs --from voice`. Line ids are referenced by
  `capture.mjs` and `storyboard.mjs`; if you add or rename a line, update those too.
- **Shots**: edit `capture.mjs` (selectors are the app's `data-testid`s), run `node scripts/all.mjs`.
- **Cards**: edit `storyboard.mjs` and `scene/scene.html`, run `node scripts/all.mjs --from timeline`.

`work/` holds everything intermediate and can be deleted; the command recreates it.
