# Development

How to run the demo, what to look at in it, the scripts, how the code is laid out, and how it is
tested. What the app does and why is in the [README](../README.md); how it works is in
[architecture](architecture.md) and [how the diff works](how-the-diff-works.md).

## Running the demo

Requires Node.js 22.13 or newer (it uses the built-in `node:sqlite`).

```bash
npm install
npm run demo
```

Open http://localhost:4300. The first run creates the demo data in `data/` (about 10 seconds)
and builds the web app. `npm run demo` runs the server in demo mode (`COUNTERSIGN_DEMO=true`), so
there is no sign-in: the menu at the top right switches between five sample people, so the same
browser can author, review and approve. Like every start, it listens on this machine only unless
`COUNTERSIGN_HOST` is set.

The demo's database is the demo's for life: the seed marks it, demo mode opens nothing else, and a
real instance refuses it. `npm start` is a real instance (below) and never the demo.

| Person          | Role                                   |
| --------------- | -------------------------------------- |
| Priya Raman     | Analyst, Acquisitions                  |
| Marcus Chen     | Associate, Acquisitions                |
| Elena Vasquez   | Vice President, Acquisitions           |
| David Okafor    | General Counsel, Legal                 |
| Sarah Whitfield | Managing Partner, Investment Committee |

`npm run reset` deletes `data/` and seeds it again.

### With accounts

Outside demo mode the server needs people to sign in, and it never opens the demo's data. Point
it at a new data folder and the first page asks for the administrator's name, address and password:

```bash
COUNTERSIGN_DEMO=false COUNTERSIGN_DATA=data-accounts npm run dev
```

For the demo's story behind real sign-in, seed a real instance into a folder of its own. The five
people become accounts with random passwords, printed once; Sarah is the administrator, and the
stamp key is the instance's own:

```bash
COUNTERSIGN_DATA=data-real npm run seed -- --real
COUNTERSIGN_DEMO=false COUNTERSIGN_DATA=data-real npm run dev
```

`npm run countersign -- user reset-password priya@example.com` (with the same `COUNTERSIGN_DATA`)
prints a link that sets a new password. The link is made from `COUNTERSIGN_BASE_URL`, or else from
`COUNTERSIGN_HOST` and `COUNTERSIGN_PORT`, so give the command the server's own.

### Signing in from scripts

In demo mode, a request without a session acts as the first sample person (Priya). To act as
another, send `POST /api/demo/sign-in` with `{"userId": "marcus"}` and keep the cookie it sets
(`countersign_session`) for the following requests; `POST /api/auth/sign-out` goes back to Priya. Switching person is limited to 120 times a minute
from one address. A
script that changes things must send either no `Origin` header or the app's own.

Outside demo mode, make an API token with `POST /api/me/tokens` from a signed-in browser and send it as `Authorization: Bearer csk_...`; a `read` token can only GET. Or sign in
with `POST /api/auth/sign-in` (`{"email", "password"}`) and keep the cookie, as a browser does.
[The API guide](api.md) has a worked example.

## A short tour

The demo has three workspaces: a single-asset acquisition (_120 Harbor Way_), a medical office
portfolio with a 12-sheet, 3,445-formula model and a 76-paragraph purchase agreement (_Bayview_),
and a fund budget-versus-actuals workbook (_Fund II_). The home page links one example request per
kind of change. On a freshly seeded demo the links below are stable.

![The Changes view of a request that contains every kind of workbook change](images/workbook-diff.png)

| To see                                                      | Open                                                  |
| ----------------------------------------------------------- | ----------------------------------------------------- |
| Every kind of workbook change in one request                | [/cr/22/changes](http://localhost:4300/cr/22/changes) |
| A formula changed across a 120-month run                    | [/cr/13/changes](http://localhost:4300/cr/13/changes) |
| One formula, and the values it recalculates                 | [/cr/14/changes](http://localhost:4300/cr/14/changes) |
| Formulas typed over with numbers (a check fails)            | [/cr/15](http://localhost:4300/cr/15)                 |
| Formatting only                                             | [/cr/16/changes](http://localhost:4300/cr/16/changes) |
| A column inserted and a column deleted                      | [/cr/17/changes](http://localhost:4300/cr/17/changes) |
| A sheet added                                               | [/cr/18/changes](http://localhost:4300/cr/18/changes) |
| Conflicts on a formula, a deleted row and an input          | [/cr/19/merge](http://localhost:4300/cr/19/merge)     |
| Paragraphs inserted, deleted and moved                      | [/cr/21/changes](http://localhost:4300/cr/21/changes) |
| A row inserted and a sheet added in a smaller workbook      | [/cr/24/changes](http://localhost:4300/cr/24/changes) |
| A request blocked until the managing partner approves       | [/cr/3](http://localhost:4300/cr/3)                   |
| Conflicts decided with the outputs recalculated as you type | [/cr/4/merge](http://localhost:4300/cr/4/merge)       |
| A Word redline (tracked changes) to download                | [/cr/6](http://localhost:4300/cr/6)                   |

A few things to try on _120 Harbor Way_:

1. **Make a change the normal way.** As Marcus, open the model, start a draft, download it, edit it
   in Excel and drop it back (or use _Edit in browser_, or the demo's _sample edited copy_). The
   draft shows the change and what it does to the five key outputs.
2. **Review and merge.** Ask for review. If levered IRR moves more than 50 bps the request needs
   Sarah's approval as well as Elena's. Approve as each, then merge: the request reports which
   changes from each side it confirmed in the written file.
3. **Resolve conflicts.** On request 4 (_Refinance case_), Main has changed the same cells since the
   draft started. Decide each conflict, watch the outputs update, merge, then open the **Evidence
   pack**.
4. **Place a returned copy.** On the lease, upload `examples/Office Lease - tenant comments.docx`.
   Its stamp says which version it was downloaded from, by whom and when; open it as a draft from
   that version.

![Conflicts decided on screen, with the key outputs recalculated for the decisions](images/conflicts.png)

## The sample files

[`examples/`](../examples) holds the files a presenter uploads or compares: copies of the Harbor
Way model and lease as they were sent out, edited copies, a copy with a mistake, the tenant's and
the lender's returned copies, and two versions of the Bayview model for the _Compare two files_
page. The server lists and serves them from this folder.

Most of them carry a version stamp: the id and SHA-256 of the stored version they were downloaded
from. They match a freshly seeded database because the seed writes the same bytes on every run. It
runs on the story's clock rather than the wall clock ([`scripts/lib/story-clock.ts`](../scripts/lib/story-clock.ts)),
so the dates that the libraries write inside each file do not change. A test
([`tests/server/examples.test.ts`](../tests/server/examples.test.ts)) fails, naming the file, when
any of them differs from what the seed writes now: after a change to the seed or to how the engine
writes files, write them again with this. It seeds the demo in a temporary folder and leaves
`data/` alone:

```bash
npm run examples
```

## Scripts

| Command                    | What it does                                                        |
| -------------------------- | ------------------------------------------------------------------- |
| `npm run demo`             | Seed the demo if there is no data, build the web app, serve it      |
| `npm start`                | Build the web app and run a real instance (`countersign serve`)     |
| `npm run seed -- --real`   | Seed the demo's story as a real instance, with accounts             |
| `npm run reset`            | Delete `data/` and seed the demo again                              |
| `npm run examples`         | Write `examples/` again, from a demo seeded in a temporary folder   |
| `npm run dev`              | API with reload on port 4300, Vite with hot reload on port 5173     |
| `npm run server`           | The server alone, with the settings in `COUNTERSIGN_*` variables    |
| `npm run countersign -- …` | The command line: file commands and operator commands (see below)   |
| `npm run check`            | Typecheck, lint, format check and unit tests, as CI runs them       |
| `npm run typecheck`        | The whole tree, then each area on its own (see below)               |
| `npm run typecheck:<area>` | One area: `engine`, `server`, `web` or `cli`                        |
| `npm test`                 | Unit and integration tests (Vitest)                                 |
| `npm run test:<area>`      | The tests in `tests/<area>/`                                        |
| `npm run test:coverage`    | All tests, with line and branch coverage of `src/` in `coverage/`   |
| `npm run e2e`              | The browser suite in a local Google Chrome (see Testing)            |
| `npm run build`            | Build the web app into `dist/web` and the server into `dist/server` |
| `npm run build:web`        | Build the web app alone                                             |
| `npm run openapi`          | Write `docs/api/openapi.json` again from the contract               |
| `npm run docs:tables`      | Write the role table in `docs/security.md` again from the policy    |
| `npm run bench:bar`        | The engine's time and memory bar on its costliest inputs (slow)     |
| `npm run lint`             | oxlint; warnings fail                                               |
| `npm run format`           | Prettier, with the repository's config                              |
| `npm run format:check`     | Prettier, checking only                                             |

`npm run demo` always runs in demo mode, and `npm run dev` and the hosted demo do unless
`COUNTERSIGN_DEMO` is set; `npm start`, `npm run server` and `countersign serve` never turn it on.
After a change to the schema of migrations 2 or 3 (before 1.0), an old `data/` refuses to open with
a message naming the migration: `npm run reset` seeds it again.

The file commands work on files alone and never open the database: `countersign diff`, `merge`,
`stamp` and `verify-evidence`, described in [the command line](cli.md). The operator commands read
the same settings as the server:

| Command                                             | What it does                                                                                       |
| --------------------------------------------------- | -------------------------------------------------------------------------------------------------- |
| `countersign serve`                                 | Run the server                                                                                     |
| `countersign migrate`                               | Bring the database up to date (the server does it too)                                             |
| `countersign backup <new folder>`                   | Copy the database and stored files, while the server runs ([self-hosting](self-hosting.md))        |
| `countersign restore <backup folder>`               | Put a backup into the data folder, which must be empty, checking every file; stop the server first |
| `countersign user list`                             | Everyone, with their address, role and whether they can sign in                                    |
| `countersign user create <email> <name> [--admin]`  | An account, and a one-time link to choose its password                                             |
| `countersign user reset-password <email>`           | End their sessions and API tokens, and print a link to choose a new password (24 hours, once)      |
| `countersign user sign-out <email>`                 | End their sessions and API tokens, without a reset                                                 |
| `countersign user set-role <email> <admin\|member>` | Make someone an administrator, or not; never the last administrator a member                       |

What the user commands change is recorded in the audit log like an administrator's changes in the
app, with no person and no address, since they run on the server itself.

The server reads its settings from `COUNTERSIGN_` variables, listed with their defaults in
[configuration](configuration.md) and `.env.example`; the port also falls back to `PORT`. The console tools in [`scripts/dev/`](../scripts/dev)
are described in their own [README](../scripts/dev/README.md).

## Project layout

```text
src/engine/        file engines: parse, diff, merge, write, recalculate, checks; no web, no database
src/server/        Express server: api/ (the route table), auth/ (who is asking), workflow/ (the rules),
                   db/ (tables, migrations), blobs/, demo/, cli.ts (operator commands)
src/cli/bin.ts     the countersign command
src/web/           React app
src/shared/        the API contract (api/) and the names the server and the web app both display
tests/             Vitest: engine/, server/, web/, and helpers.ts they share
scripts/           demo data (seed, lib/), start, the browser suite (e2e/), developer tools (dev/)
examples/          the sample files above
deploy/vercel/     build and entry point of the hosted demo
docs/              this page, architecture, configuration, how the diff works, limitations, images
```

### Areas and what they may import

The code is checked in three areas, each with its own TypeScript config:

| Area   | Config                 | Covers                                                                        | Proves                                           |
| ------ | ---------------------- | ----------------------------------------------------------------------------- | ------------------------------------------------ |
| engine | `tsconfig.engine.json` | `src/engine`, `tests/engine`, and the file builders in `scripts/lib`          | the engine imports no server, web or shared code |
| server | `tsconfig.server.json` | `src/server`, `src/shared`, `src/engine`, `scripts`, `deploy`, `tests/server` | nothing there imports the web app                |
| web    | `tsconfig.web.json`    | `src/web`, `src/shared`, `src/engine`, `tests/web`                            | the web app imports no server code               |

Each is a `composite` project, which makes TypeScript fail (error TS6307) when a file imports
one outside the config's list; that is what makes the last column hold. Three engine tests build
their workbooks with the seed's builders in `scripts/lib` (and `scripts/seed-files.ts`), which
import only the engine, so the engine config lists them too. `tsconfig.json` covers everything
and is what editors use.

The linter enforces the same boundaries file by file and adds one: the web app imports the engine
only through [`src/engine/browser.ts`](../src/engine/browser.ts), never its Node entry
(`src/engine/index.ts`) or its internals. The rules are the `no-restricted-imports` overrides in
[`.oxlintrc.json`](../.oxlintrc.json).

## Testing

`npm test` runs the unit and integration tests: the workbook and document engines on generated
files and on the seeded models, the patch writer's fidelity (untouched package parts stay byte for
byte identical), key outputs and tracing, the workflow rules end to end on a temporary database, the
API's input checks and error answers, identity (sessions and their expiry on a moved clock, tokens
and their scope, the cross-site check, limits, invitations, reset links), demo mode, the operator
commands, and serving the web app. The server tests start the app on a free port with
[`tests/server/harness.ts`](../tests/server/harness.ts), whose `ApiClient` keeps its session cookie
as a browser does, and whose password hashing is a thousand times cheaper than the real one.

Tests run in Node. A test that renders React components (`.test.tsx` under `tests/web`) starts
with the comment `// @vitest-environment jsdom` to get a browser-like DOM, and uses
[Testing Library](https://testing-library.com/docs/react-testing-library/intro/) to render and
click; [`tests/web/dom-setup.ts`](../tests/web/dom-setup.ts) unmounts what each test rendered.

`npm run e2e` seeds its own copy of the data, builds the app into its own folder, starts it on port
4310 and drives the whole workflow in Google Chrome (set `CHROME_PATH` if Chrome is not in the
usual place): uploads, reviews, merges with conflicts, documents, returned copies, the editor and
every kind of change. It checks each merged file by reading it back, and writes screenshots and a
log of passed checks to `test-results/e2e-4310/`. It reads `examples/` but does not write it, and it
leaves the local demo's `data/` and `dist/` alone.

The suite uses three ports: `E2E_PORT` for the demo, the next for a fresh installation (setup and
sign-in), and the one after for a server whose merge budget is a few cells
(`COUNTERSIGN_LIMIT_MERGE_CELLS`), started only for the flow that merges over it. All three
listen on 127.0.0.1 only. If one is taken, the run stops and names it; it never stops a program it
did not start.

Set `E2E_PORT` to run a second suite beside the first, three ports along. Every folder a run
writes is named after its port: the data in `countersign-e2e-<port>` under the system's temporary
folder, the build in `dist-e2e/<port>/`, the results in `test-results/e2e-<port>/`.

```bash
E2E_PORT=4313 npm run e2e
```

CI ([`.github/workflows/ci.yml`](../.github/workflows/ci.yml)) runs the typecheck, lint, format
check, unit tests and build on every push and pull request. The browser suite is not part of CI: it
has been run on macOS only, and has not been tried on a hosted runner.

Tooling notes:

- Linting uses [oxlint](https://oxc.rs/docs/guide/usage/linter) rather than typescript-eslint,
  because typescript-eslint does not support TypeScript 7, which this project uses. The rule names
  are the same (`typescript/*`, `react-hooks/*`, `jsx-a11y/*`, `import/no-cycle`).
- The compiler runs with `strict` plus `noUnusedLocals`, `noUnusedParameters`, `noImplicitOverride`,
  `noFallthroughCasesInSwitch` and `noImplicitReturns` (`tsconfig.base.json`).
  `noUncheckedIndexedAccess` is off: it reports about 670 sites, nearly all lookups into arrays and
  records inside alignment and merge loops whose indexes come from the same structure, where a
  check would add noise rather than catch bugs.

## The hosted demo

[`deploy/vercel/build.mjs`](../deploy/vercel/build.mjs) builds the demo in Vercel's prebuilt
format: the web app for the CDN, the API bundled into one function with a freshly seeded database
and `examples/` beside it. Deploying is a separate step:

```bash
node deploy/vercel/build.mjs
```

```bash
vercel deploy --prebuilt --prod
```

The function copies the seeded data to `/tmp` on a cold start, so visitors' changes last until the
function goes cold ([`deploy/vercel/entry.ts`](../deploy/vercel/entry.ts)).

There the engine runs in the request's own thread, not in workers, so the worker heap, the time
limit on a task and the queue do not apply. The demo has small limits of its own instead: uploads
of at most 10 MB and workbooks of at most 50,000 cells (`COUNTERSIGN_MAX_UPLOAD_MB` and
`COUNTERSIGN_LIMIT_CELLS` in the project's settings override them). Vercel's own function timeout
ends anything that still runs too long.
