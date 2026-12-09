# Countersign 1.0: build plan

This is the plan for turning the proof of concept into a product a team can install and rely on. It replaces the earlier strategy plan, which now lives in `docs/research/product-strategy.md`.

Written 10 December 2026. When 1.0 ships, what was built moves to `CHANGELOG.md`, what was left out moves to `docs/roadmap.md`, and this file is deleted.

## 1. What 1.0 is

A self-hosted web application and a command line. A team installs it with Docker or Node, signs in, keeps workbooks and documents in workspaces, and changes them through drafts and change requests that are reviewed, approved and merged. The diff and merge engine already exists and stays the centre of it. What the proof of concept lacks is everything around the engine that makes software safe to put real files in:

- people can sign in, and can only do what their role allows;
- the database upgrades in place, and can be backed up and restored;
- a hostile or oversized file cannot take the server down;
- heavy work does not block other users;
- an operator can configure, deploy, monitor and upgrade it from documentation alone;
- other tools can talk to it (API tokens, webhooks, external checks, a command line, Git drivers).

### Not in 1.0

Single sign-on (OIDC, SAML) and two-factor sign-in, more than one server process, PostgreSQL or object storage, live co-editing, Office add-ins and desktop sync, PowerPoint, comparing charts and pivot tables, third-party timestamps on evidence. These go to `docs/roadmap.md`. Nothing in 1.0 may be a stub for them: no unused adapters, no unreachable code.

## 2. The bar

Every change is held to these. A milestone is not done until they hold.

1. **Strict TypeScript, no `any`, no non-null assertions without a comment saying why they are safe.** Types describe the domain; a function that can fail says so in its return type or throws a typed error.
2. **Small modules with one job.** A file that needs a table of contents is two files. No abstraction with a single user. No dead code, no commented-out code, no stubs.
3. **Deny by default.** A route without a declared permission fails a test. Input is validated at the boundary with a schema, and code behind the boundary trusts its types.
4. **Tests come with the change.** Every route has an integration test, every permission rule has a row in the role matrix test, every limit has a test that hits it, every bug fix has a test that failed before it.
5. **Nothing secret in logs, errors or the repository.** No passwords, tokens, file contents or formula text in a log line.
6. **Measured, not assumed.** Performance claims in the documentation come from a script in the repository that anyone can run.
7. **Documentation changes with the code.** A new setting is in `docs/configuration.md` and `.env.example` in the same change.
8. **Few dependencies, each justified.** The list in section 4 is the whole list. Adding one needs a reason written in the milestone report.
9. **Writing.** Comments say why, not what. User-facing text is plain and specific: what happened and what to do next.

`npm run check` (types, lint, format, tests) passes at every milestone.

## 3. Repository layout

```
src/
  engine/      reads, compares, merges and writes files; imports nothing else in src/
  server/      HTTP API, database, workflow, identity, workers
  web/         React app
  shared/      the API contract (schemas and types) and UI vocabulary, used by server and web
  cli/         the `countersign` command
tests/
  engine/  server/  web/  cli/
scripts/       dev server, seed, browser suite (scripts/e2e), developer tools
benchmarks/    engine and server timing scripts and their recorded results
examples/      sample workbooks and documents
deploy/        Dockerfile support files, compose example, the Vercel demo build
docs/          guides, architecture, API, images, media, research
tools/explainer-video/   the pipeline that records the README's video and GIFs
```

Root files: `README.md`, `LICENSE`, `CHANGELOG.md`, `CONTRIBUTING.md`, `CODE_OF_CONDUCT.md`, `SECURITY.md`, `Dockerfile`, `docker-compose.yml`, `.env.example`, `package.json` and the tool configuration.

Import boundaries are enforced by lint and by per-area type checking: the engine imports nothing outside itself; the web app imports only `src/shared` and `src/engine/browser`; the server never imports the web app.

## 4. Decisions

Each is settled. If one turns out to be wrong during the build, say so in the milestone report with the evidence, and propose the replacement before building on it.

**D1. One package, one process.** Node 22.13 or later, one server process plus worker threads. Production runs bundled JavaScript from `dist/`, never `tsx`.

**D2. SQLite through `node:sqlite`.** No native module to compile. WAL mode, foreign keys on, busy timeout set. Forward-only numbered migrations in `src/server/db/migrations/`, each applied in a transaction at startup and recorded in a `schema_migrations` table. Migration 1 is today's schema exactly, so an existing proof-of-concept database is adopted and upgraded in place. Every foreign key the schema implies is declared, and every column a query filters or orders by is indexed.

**D3. Files on disk, addressed by SHA-256,** behind one small `BlobStore` interface with one implementation. Uploads are streamed to a temporary file and hashed as they arrive, never held whole in memory by the request. Blobs that no version, copy or pending upload refers to are collected by a periodic sweep.

**D4. Accounts.** Email and password. Passwords are hashed with scrypt from `node:crypto` (N=2^17, r=8, p=1, per-user salt, parameters stored with the hash so they can be raised later), compared in constant time. Minimum length 10, no composition rules, never logged. The first visit to a fresh install is a setup page that creates the administrator. Setup exists only while nobody has the administrator role, however that person was made, and the check and the write happen in one transaction. After that, accounts are created by invitation or by an administrator; there is no open sign-up. Sign-in does the same work for an address it does not know as for a wrong password. Invitation and reset links are single use even when two requests arrive at once, carry their token after `#` so it never reaches a log, and are built by one function in the contract that the web app routes from (`/invite`, `/reset-password`).

**D5. Sessions.** An opaque 256-bit random token in an `HttpOnly`, `SameSite=Lax` cookie, `Secure` whenever the configured base URL is HTTPS. The database stores only the SHA-256 of the token. Idle timeout 14 days, absolute lifetime 30 days, both configurable. A password change ends every other session and keeps that person's API tokens. A password reset, by link or by the operator, ends every session and every API token of that person. Users can see and end their sessions.

**D6. Cross-site requests.** Every state-changing request authenticated by cookie must come from the app's own origin (`Origin` or `Sec-Fetch-Site` checked on the server); anything else is refused. Requests authenticated by an API token are exempt: the check runs after authentication and goes by how the request was in fact authenticated, not by the presence of a header. CORS stays off.

**D7. API tokens.** Personal tokens of the form `csk_<id>_<secret>`, shown once, stored as a hash, with a scope (`read` or `write`), an optional expiry and a last-used time. A token never has more access than its owner, and it cannot call anything that changes who has access or what the rules are: members, invitations, tokens, sessions, passwords, workspace settings and review rules, webhooks and instance administration all need a signed-in session. That holds on every route, including the ones that need no sign-in, such as accepting an invitation. A token works within the workflow (files, drafts, change requests, reviews, merges, checks).

**D8. Roles.** Instance: `admin`, `member`. Workspace: `owner`, `editor`, `reviewer`, `viewer`.

| Action | viewer | reviewer | editor | owner |
|---|---|---|---|---|
| Read files, versions, diffs, change requests, evidence | yes | yes | yes | yes |
| Comment, review (approve or request changes) | | yes | yes | yes |
| Upload files, start drafts, add versions to own draft, open change requests | | | yes | yes |
| Close or reopen own change request, set its reviewers, close own draft | | | yes | yes |
| Merge when the rules are satisfied | | | yes (unless the workspace restricts merging to owners) | yes |
| Act on other people's drafts and change requests, lock and tag versions, key outputs | | | | yes |
| Workspace settings, rules, members, invitations, webhooks | | | | yes |

Instance administrators manage users, instance settings and the audit log, and can make themselves owner of any workspace (which is audited). Anyone signed in can create a workspace and becomes its owner, unless an administrator has set the instance so that only administrators can; creating one needs a session, not a token, and is audited. Someone who is not a member of a workspace gets 404 for everything in it, not 403. All of this lives in one module, `src/server/auth/policy.ts`, as data plus one `can(actor, action, resource)` function. Each route declares its action. Self-approval stays forbidden.

**D9. Demo mode.** `COUNTERSIGN_DEMO=true` starts the sample data with the five sample people, signs a visitor in as one of them without a password, and shows the "act as" menu with a banner saying the data is a demo. Invitations, tokens, webhooks, email and administration are off in demo mode. Every demo-only route and module lives under `src/server/demo/` and `src/web/demo/` and is registered only when the mode is on. The hosted demo and the README's recordings run in demo mode. Outside demo mode none of that code is reachable. Demo mode cannot be on by accident. A database is a demo database or a real one for life: the seed marks it, demo mode refuses to start on a database without the mark, and a start without demo mode refuses one with it. Nobody is a sample person because they lack a password, the server warns in its log that it is serving sample data without sign-in, and the documented way to run a real instance never turns the mode on.

**D10. One contract.** `src/shared/api/` holds a zod schema for every request and response. The server validates every request with them, and in tests validates its responses too. The web client's types come from the same schemas. An OpenAPI 3.1 document is generated from them, served at `/api/openapi.json`, and checked into `docs/api/openapi.json` by a script that fails the build when it is stale. Every request body is a strict object: an unknown key is refused with a message naming it, and every number, string and list has a bound. A field has the same name in a request as in the record it changes. Field names in every request and response are camelCase, whatever the column behind them is called; the table modules do the mapping. The hand-written readers in `api/http.ts` and the duplicate view types on the server go away.

**D11. Routes are data.** Each route is declared as an object: method, path, who may call it (public, signed-in, token scope), the permission action, request and response schemas, and the handler. One function mounts them. This is what makes the permission test, the contract test and the OpenAPI document possible without hand-kept lists.

**D12. Engine work runs in workers.** A pool of worker threads (piscina) runs every parse, diff, merge, write, recalculation and check. Each task has a time limit and a memory limit; a task that exceeds one is terminated and reported as a clear error. The pool has a bounded queue; when it is full the server answers 503 with `Retry-After`. The request thread never calls the engine directly, which a lint rule enforces.

**D13. Bounded caches.** Parsed models and derived results are cached by content hash, bounded by bytes (not entry count), least recently used out first. Diff summaries stay persisted in the database. Cache sizes are settings.

**D14. Limits on what a file may contain,** enforced by the engine through one reader. It reads the zip directory once and requires it to be exact, unpacks each part once under a size cap with a checksum check, and gives every parser only parts rebuilt from those verified bytes: no parser sees an uploaded file. Every XML part goes through one strict, linear scan that refuses what it does not fully understand (a document type declaration, an unknown entity, nesting past the depth limit), and counting happens in that scan and fails closed. The limits cover zip entries, unpacked size, the size of one part, XML elements and depth, sheets, rows, columns, cells, merged ranges, text and paragraphs; there is no compression-ratio limit, because ordinary Office files compress a thousand times and absolute sizes stop a bomb. The limits bound what the parsers allocate and are measured together: no file accepted under the defaults may make any engine operation (read, compare, merge, edit, write, recalculate, trace, check, stamp) grow memory by more than 1.5 GB or take longer than 30 s on the build machine. Where limits on the file cannot bound an operation, the operation has a work budget and degrades in a stated way with a notice: a comparison falls back to reporting unmatched paragraphs as deleted and inserted, and a workbook whose formulas reach too many cells is accepted but not recalculated, with the checks that need recalculated values reported as not run. A command measures the worst accepted file for every operation, each in a fresh process, and fails when one passes the bar; the measurements live in `benchmarks/engine/RESULTS.md`. Strictness is for the parts the engine's parsers and patterns read: no pattern reads XML unless the scan has enforced the form the pattern assumes, a part nothing parses is carried as verified bytes without being judged, and anything a writer produces from an accepted file is itself accepted. Every limit is a setting. A file over a limit is refused with a message that names the limit.

**D15. HTTP hardening.** `helmet` with a strict Content-Security-Policy (no inline script, no third-party origins), HSTS when on HTTPS, no framing. Rate limits on sign-in, password reset, invitations, uploads and the stateless compare, kept in memory and keyed by address and account. Downloads set `Content-Disposition` safely for any file name and are never cached by shared caches. Errors returned to clients never include stack traces or internal paths.

**D16. Audit log.** An append-only `audit_events` table records security-relevant actions: sign-in and failed sign-in, password and role changes, invitations, token creation and revocation, settings and rule changes, merges, locks, administrator access to a workspace. It records who, what, the target, when, the address and the request id. It is separate from the activity feed people see on a file. Administrators can read and export it.

**D17. Evidence that can be checked.** Each instance creates an Ed25519 key pair on first start. Evidence packs are signed with it over a canonical form of their content, and `countersign verify-evidence` checks a pack and, optionally, the files it names, offline. Version stamps carry an HMAC so the app can tell a stamp it wrote from one that was edited; the screen says which.

**D18. Notifications.** In the app: a bell, an inbox, read and unread. By email when SMTP is configured (nodemailer), with per-person preferences. Events: review requested, review submitted, comment or reply on your change request, mention, approvals dismissed by a new version, merged, closed, invited. Without SMTP, invitation and password-reset links are shown to the person who created them, to pass on themselves.

**D19. Webhooks.** Per workspace, signed with HMAC-SHA256, delivered from a queue stored in the database with retries and backoff, with a delivery log and a redeliver button. The sender refuses private, loopback and link-local addresses (resolved before connecting, no redirects followed) unless the operator allows them.

**D20. External checks.** Other systems can report a named check on a version of a change request through the API, the way commit statuses work. They appear beside the built-in checks, and a workspace can name the checks that must pass before merging. This replaces the unconnected remote-runner stub, which is deleted along with the unused storage stub.

**D21. Review rules.** Per workspace: required approvals, required checks by name, dismiss approvals when a new version arrives, the key-output impact rule, who may merge (editors or owners only), and default reviewers per file who are requested automatically.

**D22. Configuration.** Environment variables prefixed `COUNTERSIGN_`, parsed and validated once at startup by a schema. A bad value stops the server with a message naming the variable. The server listens on 127.0.0.1 unless told otherwise; the container image sets the address itself. The base URL is parsed once, must be an origin with no path, and decides both the cross-site check and whether cookies are `Secure`. Documented in `docs/configuration.md` and `.env.example`.

**D23. Logs.** One JSON object per line on standard output: time, level, message, request id, user id, route, status, duration. A small logger in the repository, no dependency.

**D24. Operations.** `/healthz` (the process is up) and `/readyz` (database open, migrations applied, worker pool alive). On SIGTERM the server stops accepting connections, lets requests finish within a deadline, then closes the pool and the database. `countersign backup` writes a consistent copy of the database and the files while the server runs; `countersign restore` puts one back.

**D25. Packaging.** A multi-stage `Dockerfile` producing a small image that runs as a non-root user with one volume, `/data`, and a health check. `docker-compose.yml` for a one-command start. `npm run build` produces `dist/` (web assets, server bundle, worker bundle, command-line bundle). `countersign serve` runs a real instance and is the image's command, and `npm start` builds and runs one from a checkout. Neither ever serves the demo; `npm run demo` does, on this machine only.

**D26. The command line.** `countersign serve | migrate | user | backup | restore` for operators, and `countersign diff | merge | verify-evidence | stamp` for files, which need no server. `diff` prints a readable summary or JSON. Git integration: a diff driver and a merge driver, documented in `docs/git.md`, so `git diff` and `git merge` work on `.xlsx` and `.docx`.

**D27. The web app.** Routes are loaded on demand. The sheet grid is virtualised (`@tanstack/react-virtual`) and is a real grid for assistive technology, with arrow-key movement. Dialogs use the native `<dialog>` with `showModal`. Every page has designed loading, empty and error states, and a fresh install without sample data is welcoming, not blank. Forms validate with the shared schemas. The stylesheet is split into design tokens and per-feature files. WCAG 2.1 AA for contrast, focus and labels. The look of the existing pages does not change.

**D28. Licence.** GPL-3.0-only, the licence of HyperFormula, which the recalculation step depends on. Every other dependency is compatible with it.

**D29. Versions.** Semantic versioning. The version and commit are shown on an About page, by `countersign --version` and at `/api/instance`.

### Dependencies

Runtime: `express`, `multer` (or its replacement by a streaming parser if D3 needs it), `exceljs`, `jszip`, `@xmldom/xmldom`, `hyperformula`, `diff`, `ssf`, `zod`, `helmet`, `nodemailer`, `piscina`, `react`, `react-dom`, `react-router-dom`, `@tanstack/react-virtual`, `lucide-react`, `@fontsource-variable/inter`.

Development: `typescript`, `tsx`, `vite`, `@vitejs/plugin-react`, `vitest`, `@vitest/coverage-v8`, `jsdom`, `@testing-library/react`, `@testing-library/user-event`, `fast-check`, `puppeteer-core`, `esbuild`, `oxlint`, `prettier`, `docx` (builds sample documents), and type packages.

## 5. Tracks and who owns which files

Milestone 0 is done by one track, alone. After it, three tracks run in parallel. A track edits only the files it owns. To change a file another track owns, ask through the coordinator; do not edit it.

| | Track A: platform | Track B: web | Track C: engine and command line |
|---|---|---|---|
| Owns | `src/server/**`, `src/shared/api/**`, `src/cli/bin.ts`, `tests/server/**`, `benchmarks/server/**`, `scripts/**` except `scripts/e2e`, `examples/**`, `deploy/**`, `Dockerfile`, `docker-compose.yml`, `.env.example`, `.github/workflows/**`, `package.json`, lockfile, tool configuration | `src/web/**`, `src/shared/kinds.ts`, `src/shared/glossary.ts`, `tests/web/**`, `scripts/e2e/**` | `src/engine/**`, `src/cli/**` except `src/cli/bin.ts`, `tests/engine/**`, `tests/cli/**`, `benchmarks/engine/**` |
| Docs | `docs/self-hosting.md`, `configuration.md`, `security.md`, `api.md`, `api/`, `architecture.md`, `development.md` | `docs/images/**`, `docs/accessibility.md` | `docs/how-the-diff-works.md`, `limitations.md`, `cli.md`, `git.md` |

`README.md`, `CHANGELOG.md`, `CONTRIBUTING.md`, `docs/roadmap.md`, `docs/media/**` and `tools/**` belong to the coordinator.

### Seams between tracks

These interfaces are fixed here so tracks can build against them before the other side exists.

1. **The API contract** (`src/shared/api/**`, Track A). Track A publishes the schemas for a group of endpoints before implementing them, starting with identity (A1). Track B builds against the schemas. Changing a published schema is called out in the milestone report.
2. **Engine limits** (Track C delivers in C1, Track A wires in A4). `src/engine/common/limits.ts` exports `type Limits`, `DEFAULT_LIMITS` and `class EngineLimitError extends Error { code: LimitCode; limit: number; actual: number }`. Every entry point that reads bytes (`parseXlsx`, `parseDocx`, `readStamp`, `stampPackage`, each engine's `parse`) takes `{ limits?: Limits }`.
3. **Evidence signatures** (Track C delivers in C4, Track A calls in A5). `src/engine/evidence.ts` exports `canonicalJson(value)`, `signEvidence(pack, privateKeyPem)` and `verifyEvidence(signedPack, publicKeyPem)`. Pure functions; the server owns the keys.
4. **Signed stamps** (Track C in C4, Track A in A5). `stampPackage(bytes, stamp, { secret })` and `readStamp(bytes, { secret })`, which returns the stamp and whether its HMAC verified.
5. **The command line.** Track C writes `src/cli/main.ts`, which exports `type Command = { summary: string; run(argv: string[]): Promise<number> }`, `fileCommands: Record<string, Command>` and `runCli(argv, commands): Promise<number>` (parsing, help, `--version`, exit codes). Nothing under `src/cli` imports the server, which `tsconfig.cli.json` and lint enforce, so file commands work without a data folder. Track A writes `src/server/cli.ts`, exporting `serverCommands: Record<string, Command>` for `serve`, `migrate`, `user`, `backup` and `restore`, and the entry point `src/cli/bin.ts`, which passes both sets to `runCli` and loads the server commands only when one is asked for. Until `bin.ts` exists, run file commands in development with `npx tsx -e "import('./src/cli/main').then(m => m.runCli(process.argv.slice(1), m.fileCommands)).then(c => process.exit(c))" -- <args>`; Track C may wrap that in a test helper.
6. **New kinds of change** (Track C adds them to the engine's types in C3; Track B shows them). A new kind arrives as its own array on the workbook or document diff, and every item carries at least `{ kind: string; label: string; before: string | null; after: string | null }`, with `before` and `after` as text a person can read. Until Track B has a designed rendering, the web app shows any array it does not know item by item with a generic row (built in B1).
7. **Package changes.** Only Track A edits `package.json`. The dependencies in section 4 are installed in Milestone 0.

### Working side by side

- Check your own area: `npm run typecheck:<area>`, `npm run test:<area>` (areas: `engine`, `server`, `web`, `cli`), and lint and format on your own paths. Run the full `npm run check` only when asked at an integration point. If your area's check fails because of a file you do not own, wait a minute and run it again; if it still fails, report it and carry on with something else.
- Format only your own files (`prettier --write <paths>`), never the whole repository.
- Ports and data folders: Track A uses port 4300 and `./data`. Track B uses 4320 for its own API process with `COUNTERSIGN_DATA` in the system temp folder, 5174 for Vite, `E2E_PORT=4333` for the browser suite and 4334 for the suite's second server without demo mode (4330 and 4331 are taken by other work on this machine). Track C uses 4340 if it needs a server. The coordinator uses 4390. Nobody stops a process they did not start.

## 6. Milestones

Each ends with its area's checks passing and a short report: what was built, decisions made, numbers measured, what is not done.

### Milestone 0: layout (one track, before anything else)

Move the app from `poc/` to the layout in section 3 with no change in behaviour; per-area type checking and tests; import boundaries in lint; install the dependencies in section 4; make seeding stop rewriting `examples/` as a side effect; let the browser suite run twice at once.

### Track A: platform

- **A1. Foundations and the first contracts.** Configuration (D22), logger and request ids (D23), typed errors and one error shape, the route table (D11), migrations with migration 1 adopting today's database (D2), the database module split by table, the blob store interface with the stubs deleted (D3, D20). Then publish the contract (D10) for identity, sessions, invitations, members, tokens, notifications and instance information, before implementing them, and convert the existing routes to schemas.
- **A2. Identity.** Setup, sign-in and sign-out, sessions, password change and reset, invitations, API tokens, rate limits, the cross-site check (D4 to D7). Demo mode isolated (D9), the seed adapted to it. Operator commands in `src/server/cli.ts`.
- **A3. Permissions and audit.** Workspace membership and roles, the policy module, every route guarded, 404 for non-members, ownership rules (D8). The audit log and the administrator API (D16). A test that walks the route table and fails on any route without a permission, and a role matrix test.
- **A4. Hardening and speed.** Streamed uploads (D3), engine limits wired to settings (D14, seam 2), the worker pool (D12), byte-bounded caches (D13), blob collection, indexes, pagination on every list, HTTP hardening (D15), health endpoints and graceful shutdown (D24).
- **A5. Working together.** Notifications and email (D18), mentions, review rules (D21), external checks (D20), webhooks (D19), search and filtered lists of change requests, signed evidence and stamps (D17, seams 3 and 4), the OpenAPI document (D10).
- **A6. Packaging.** The production build, Docker image and compose file (D25), backup and restore (D24), the Vercel demo in demo mode, the CI and release workflows.
- **A7. Documentation for operators:** self-hosting, configuration, security (what it defends against and what it leaves to the operator), API, architecture, development.

### Track B: web

- **B1. Foundations (needs no new API).** On-demand routes; an error boundary and shared loading, empty and error components; an API client that handles non-JSON bodies, expired sessions and cancelled requests; the stylesheet split into tokens and per-feature files with no visual change; the virtualised, keyboard-navigable grid; native dialogs with focus kept inside; an accessibility pass; the generic row for unknown kinds (seam 6); the 400 to 600 line pages broken into components with one job each; component tests. Fix two known bugs: the evidence page's breadcrumb always links to the first workspace, and expanding a folded run of unchanged paragraphs shows only the first.
- **B2. Identity.** Setup, sign-in, sign-out, accept an invitation, forgot and reset password, what happens when a session ends mid-work. The "act as" menu only in demo mode, with its banner (D9).
- **B3. Settings and administration.** Profile, password, sessions, tokens, notification preferences. Workspace: general, members and invitations, review rules, required checks, webhooks and their deliveries. Instance: users, audit log, settings. Creating a workspace. Controls a role cannot use are hidden or disabled with the reason.
- **B4. Working together.** The notification bell and inbox, mention completion in comments, the change request list with filters and search, external checks, designed rows for the new kinds from C3, the verified-stamp and signed-evidence indicators.
- **B5. Finish.** First-run experience on an empty install, an About page, print styles for evidence, a keyboard shortcut sheet, tablet widths.
- **B6. Browser suite.** Flows for sign-in, invitation, each role's limits, and every new screen, alongside the existing flows, which now sign in for real.

### Track C: engine and command line

- **C1. Limits and safe reading (D14, seam 2).** One guarded function opens every archive. Tests with hostile files: a zip bomb, a quine, thousands of entries, traversal names, a document type declaration, a sheet of ten million declared cells.
- **C2. Known bugs.** The Word merge self-check can excuse an unexplained difference in another paragraph. The patch writer leaves a drawing anchored on a deleted row. The Word redline export leaves out a deleted table.
- **C3. Compare more of the file.** Workbooks: defined names, cell notes, data validation, conditional formats, sheet order and visibility. Documents: headers and footers, footnotes and endnotes, and a clear notice when a document arrives with tracked changes (they are still read as accepted). Each is diffed, shown as its own kind, merged three ways at the level of the item, and kept by both writers.
- **C4. Signatures (D17, seams 3 and 4).**
- **C5. The command line (D26, seam 5):** the entry point, `diff`, `merge`, `verify-evidence`, `stamp`, a readable text rendering of a diff, JSON output, exit codes, and the Git diff and merge drivers.
- **C6. Proof.** Property tests with `fast-check` for the invariants: a file compared with itself has no changes; merging a draft into an unchanged Main gives the draft; merging is symmetric when there are no conflicts; a written file read back equals the model that was written; a patch-written file differs from Main only in the parts the plan names. Benchmarks in `benchmarks/` on the sample model and on generated workbooks of 50,000 and 500,000 cells, with the numbers recorded, and fixes where a number is poor.
- **C7. Documentation:** how the diff works (the new kinds), limitations (rewritten for 1.0), the command line, Git.

Stretch for Track C, only after C1 to C7: detect rows moved within a sheet and report them as moved rather than deleted and inserted.

### Integration (coordinator, with all tracks)

Full `npm run check`, the browser suite, a security review of the whole change, the benchmarks, a clean install from the documentation in Docker, the README brought in line with the code, the GIFs re-recorded where the screen changed, the hosted demo redeployed in demo mode, version 1.0.0 tagged and released.

## 7. Targets

Measured by scripts in `benchmarks/` on the machine the build runs on, reported with the hardware. Missing a target is a finding to report with the number, not a reason to change the target quietly.

| What | Target |
|---|---|
| Event-loop delay while a 500,000-cell workbook is parsed | p99 under 50 ms (proves the work is off the request thread) |
| A cached change-request page's API calls | p95 under 100 ms |
| The 12-sheet sample model: parse, diff | under 100 ms, under 250 ms |
| A 500,000-cell workbook: parse, diff, peak worker memory | under 8 s, under 8 s, under 1.5 GB |
| JavaScript needed to show the sign-in page | under 120 kB gzipped |
| Scrolling a 50,000-row sheet | no frame over 32 ms on the build machine |
| Server start to ready, existing database | under 2 s |

## 8. Done

1.0 is done when all of this is true:

- A stranger can go from `docker compose up` to a merged change request using only `docs/self-hosting.md`.
- Every route declares a permission and has an integration test; the role matrix test covers every action in D8.
- A database from the proof of concept upgrades in place and its change requests still open.
- The hostile-file tests pass, and none of them makes another request slower than the event-loop target.
- `npm run check` and the browser suite pass; the production build runs under Docker as a non-root user.
- No stub, no demo code reachable outside demo mode, no dependency that is not used.
- The documentation in section 5 exists and matches the code, and the README's claims are true of the code on `main`.
