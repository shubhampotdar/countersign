# Countersign explainer video

A 6 minute 42 second explainer of Countersign, the app at this repository's root (`../..`): change requests for Excel
workbooks and Word documents, reviewed and merged the way software teams handle pull requests.

Every screen in the video is a real screenshot of the app, taken while a script clicked and typed in it.
The pointer, zooms, highlight boxes, captions and the cards between chapters are drawn on top
afterwards. The people, property and numbers are the demo's fictional data.

The finished files are attached to this repository's GitHub release (see the Releases page), not kept in
the tree:

- `countersign-explainer.mp4`: narrated, with burned-in captions. 1920×1080, 30 fps, H.264 and AAC.
- `countersign-explainer-captions-only.mp4`: the same picture and captions with a silent audio track.

## What it shows

| Time | Chapter                                                                                                                                 |
| ---- | --------------------------------------------------------------------------------------------------------------------------------------- |
| 0:00 | The problem: a model and a lease passed around by email                                                                                 |
| 0:20 | Reading an Excel diff: the change list, the sheet, the cell details                                                                     |
| 1:10 | Five kinds of change: input, formula, recalculated, inserted, deleted (rows and columns), with the filter chips and Previous / Next     |
| 2:59 | What it does to the outputs: key outputs before and after, "Driven by" under each output, "Moved by" on a recalculated cell             |
| 3:58 | Review: the pull-request analogy, checks (one failing and blocking a merge), approvals, resolving conflicts with Main, a verified merge |
| 5:13 | Comments on a cell                                                                                                                      |
| 5:29 | Word documents: a redline with inserted and deleted words, a new and a removed paragraph, a comment on a paragraph, approval and merge  |
| 6:30 | Close                                                                                                                                   |

The full narration with a timestamped shot list is in [script.md](script.md).

Contact sheets of two chapters (a frame every 4 seconds) and close-ups of the outputs chapter:

![Contact sheet: the Excel diff tour and the five kinds of change](checks/contact-sheet-excel.jpg)
![Close-ups: outputs, Driven by and Moved by](checks/outputs-closeups.jpg)
![Contact sheet: the Word lease redline](checks/contact-sheet-word.jpg)

## How it is made

```
narration.json ──► voice (Kokoro, local) ──► voice-timing.json ─┐
                                                                ├─► build-timeline ──► render ──► finish ──► MP4s
the app ──► snapshot, seed ──► prepare ──► capture (Chrome) ────┘     (+ storyboard)   (Chrome +   (mix, mux)
                                                                                         ffmpeg)
```

1. **A private copy of the app.** `scripts/app.mjs` copies what the app needs to run from the repository
   root (`src`, `scripts`, `examples`, `package.json`, the lockfile, the TypeScript and Vite configs; never
   `tools/`, `docs/` or data) into `work/app`, builds its web front end, seeds fresh demo data into
   `work/data` and starts it on its own port (4320). Recording approves and merges change requests, so it
   never runs against anyone else's instance or data.
2. **Examples.** `scripts/prepare.mjs` finds the seeded change requests the video films (by title, since ids
   are not fixed) and adds the one example the seed lacks: a lease change request that removes a
   paragraph. It uses the app's own API, the same call its document editor makes.
3. **Footage.** `scripts/capture.mjs` is the shot list, one function per chapter. It drives the app in
   headless Chrome (puppeteer-core) at 1440×810 and 2× pixel density, with real clicks and typing. After
   every action it saves a full-page screenshot and records a step: the narration line it belongs to, where
   the pointer clicked, what the camera should frame and what to highlight, all as boxes in page
   coordinates. The browser driver is in `scripts/lib/recorder.mjs`.
4. **Voice.** Kokoro, a local neural text-to-speech model, reads `narration.json` (`text` is the caption,
   `say` is a respelling where the voice needs one, `pause` is the silence after a line). It writes one WAV
   and the start and end of every line and word. Those timings are copied to `voice-timing.json`, which is
   committed.
5. **Timeline.** `scripts/build-timeline.mjs` puts each step at its moment in its narration line (`at` is a
   fraction of the line), then works out camera moves, pointer paths, highlight times, captions (cut from
   the word timings at sentence and clause ends) and chapter chips. `scripts/storyboard.mjs` holds the
   cards and chapter names. The result is `work/timeline.json`; `script.md` is written alongside.
6. **Picture.** `scene/scene.html` draws any moment of the video with `seek(t)`, a pure function of time.
   `scripts/render.mjs` opens it in several headless Chrome workers, each rendering a range of frames and
   piping them to ffmpeg (H.264, CRF 18), then joins the segments.
7. **Sound and files.** `scripts/finish.mjs` synthesizes a soft click for every pointer click, mixes the
   clicks under the voice, normalizes to -16 LUFS in two passes, and writes both MP4s.
8. **Checks.** `scripts/check.mjs` writes contact sheets, stream facts, per-line voice levels and timing
   checks (no click under a card, no caption overlapping the next line) to `work/checks/`.

Nothing is downloaded and no outside service is called at any step.

## Running it

You need:

- Node.js 22.13 or later.
- The app's dependencies installed (`npm install` at the repository root). This folder has no
  dependencies of its own; it uses the app's `puppeteer-core`.
- Google Chrome or Chromium.
- ffmpeg with libx264 (the `loudnorm`, `ebur128` and `drawtext` filters are used).
- rsync.
- For the narrated version: Kokoro (see "The voice" below). Without it, use `VOICE=none`.

Then, from this folder:

```bash
node scripts/all.mjs
```

It takes about 20 minutes on a recent laptop: recording about 8 minutes, voice 1 to 2, rendering about 6.
It checks for every tool it will need before starting and says what is missing.

```bash
VOICE=none node scripts/all.mjs
```

builds the captions-only video without Kokoro, using the committed `voice-timing.json`. It refuses to run
if the lines in `narration.json` (ids and text) no longer match those timings.

Other entry points:

- `node scripts/all.mjs --help`: the steps and settings.
- `node scripts/all.mjs --from timeline`: re-render without recording again, after changing cards or timing.
  Use `--from voice` after changing words. Starting at `prepare` or `capture` seeds fresh data first.
- `node scripts/all.mjs --no-snapshot`: keep the current copy of the app in `work/app`.
- `node scripts/render.mjs --stills 12.5,40`: single frames as PNG in `work/stills`, for checking a moment
  without rendering the whole video.
- `npm run check`: contact sheets for the whole video, stream facts and timing checks in `work/checks/`.

Everything intermediate goes to `work/`, which is not committed and can be deleted.

### The README's GIFs and the small copy

```bash
npm run gifs
```

records the eight product GIFs in `../../docs/media/` (about three minutes): a fresh copy of the app is
seeded first, because two of them merge and upload. Each is 1200x720 at 12 fps, recorded at that
viewport so the app's text is at its real size, with a drawn pointer and no captions, and ends with a
short fade back to its first frame so it loops. Like the stills, every frame is in a fixed language and
time zone with every time redrawn against a fixed "now" (`scripts/lib/steady.mjs`), so no GIF shows
when it was recorded. `node scripts/gifs.mjs diff-tour` records one; four-frame
contact sheets for review go to `work/gif-review/`. The shot lists are in `scripts/gifs.mjs`, the frame
recorder in `scripts/lib/frames.mjs`.

Two of them need examples the video does not use: a lease request whose merge combines paragraphs,
takes a paragraph from each side and has one conflict to decide (`prepare.mjs --readme` adds it) and the search word in `find-in-sheet`, which must match at least two
cells or the recording stops and says so.

```bash
npm run readme
```

re-takes everything in the README and the docs: the stills in `../../docs/images/` (`scripts/stills.mjs`)
and the GIFs, on a freshly seeded copy. Some stills show the refinance request before its merge and some
after, and the merge-conflict GIF merges it, so the stills are taken in two phases around the GIFs:
`node scripts/stills.mjs --phase before|after [name ...]` (a still that does not show that request can be
taken in either). Each still is cut to what it shows: as wide as one element and from the top of one to
the bottom of another, so nothing is cut at the side and no half row shows. It is taken in a fixed
language and time zone, with every time redrawn against a fixed "now" (plain-text clock times included)
and no pointer, caret or toast, so a re-take changes only what changed in the app. File hashes and
the installation’s signing key may still differ between seeds.

```bash
npm run inline
```

writes `countersign-explainer-inline.mp4`, a copy of the narrated video under 10 MB for GitHub's inline
player (720p, 15 fps, mono speech audio, two-pass H.264). It is not committed.

### Settings

Set these in the environment or in `.env` in this folder (not committed; copy `env.example`).

| Variable         | Default                                           | Meaning                                                        |
| ---------------- | ------------------------------------------------- | -------------------------------------------------------------- |
| `APP_DIR`        | `../..` (the repository root)                     | the app to film                                                |
| `VIDEO_PORT`     | `4320`                                            | port for the private copy; 4300, the app's default, is refused |
| `CHROME_PATH`    | the usual install path on macOS, Linux or Windows | Chrome or Chromium binary                                      |
| `FFMPEG`         | `ffmpeg` on `PATH`                                | ffmpeg binary                                                  |
| `VOICE`          | `kokoro`                                          | `none` skips the voice and writes only the captions-only video |
| `KOKORO_NARRATE` | none                                              | path to the narration script (below)                           |
| `KOKORO_PYTHON`  | `.venv/bin/python` next to it                     | the Python that has Kokoro's dependencies                      |
| `CHECK_FONT`     | Arial Bold on macOS, DejaVu Sans Bold on Linux    | font for the contact-sheet timestamps                          |

### The voice

The narration is Kokoro-82M (the `kokoro-onnx` package and its published model files), voice `af_heart` at
speed 1.04, run locally. The small script that drives it is not part of this repository. Any
text-to-speech step can take its place if it is called as

```
<python> <narrate.py> narration.json work/audio/
```

and writes `work/audio/narration.wav` (every line with its pause, in order) and `work/audio/timeline.json`
in the shape of `voice-timing.json`: `{ duration, lines: [{ id, beat, text, start, end, words: [{ w, start, end }] }] }`.
Kokoro gives no word timestamps, so word times are spread over each line by word length; line times are
exact.

## Changing it

- **Words:** edit `narration.json`, then `node scripts/all.mjs --from voice`. Line ids are used by
  `capture.mjs` and `storyboard.mjs`; a new or renamed line needs updating there too, which means
  recording again.
- **Shots:** edit `scripts/capture.mjs` (selectors are the app's `data-testid` attributes), then
  `node scripts/all.mjs`.
- **Cards:** edit `scripts/storyboard.mjs` and `scene/scene.html`, then `node scripts/all.mjs --from timeline`.
- **GIFs:** edit the function for that GIF in `scripts/gifs.mjs`, then `npm run gifs`.
- **Formatting:** `npm run format` (Prettier, with the repository's `.prettierrc.json`).

## What will differ on another machine

- **The footage follows the app.** The shot list finds elements by the app's test ids and the seeded
  change requests by title. If the app's screens, seed data or layout change, shots can fail or frame
  something else; the run stops with the selector that was not found. The video was recorded from the
  app as it was on 26 November 2026, the GIFs on 9 December 2026.
- **The voice needs Kokoro.** Its model files and driver script are not in this repository. Without them
  only the captions-only video can be rebuilt (`VOICE=none`), and only while `narration.json` matches
  `voice-timing.json`.
- **Pixels and timings vary a little.** Fonts, Chrome and ffmpeg versions change text rendering and
  encoding slightly. Rendering is deterministic for a given timeline, but a new recording gives new page
  heights and element positions, so camera framing can shift.
- **Speed** depends on the machine; rendering uses up to six workers.

`scene/inter.woff2` is the Inter typeface (SIL Open Font License 1.1), copied from the app's
`@fontsource-variable/inter` dependency (`inter-latin-wght-normal.woff2`).
