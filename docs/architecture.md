# Architecture

Countersign is one Node.js process that serves a React app and a JSON API, keeps metadata in SQLite
and file contents in a content-addressed blob store, and does everything specific to spreadsheets or
documents in a file engine that knows nothing about the web or the database.

```mermaid
flowchart LR
  subgraph Browser
    Web["React app<br/>src/web"]
  end
  subgraph Server["Node.js process"]
    API["JSON API<br/>src/server/api"]
    WF["Workflow<br/>src/server/workflow"]
    Cache["Model cache"]
    Runner["Check runner"]
    Engine["File engines<br/>src/engine"]
  end
  DB[("SQLite<br/>data/countersign.db")]
  Blobs[("Blob store<br/>data/blobs")]

  Web -- "fetch /api/..." --> API
  API --> WF
  WF --> DB
  WF --> Blobs
  WF --> Cache
  WF --> Runner
  Cache --> Engine
  Runner --> Engine
  WF --> Engine
```

The dependency rule is one-way: `src/web` and `src/server` import the engine, the engine imports
neither. The server reaches the engine through `src/engine/index.ts`; the web app through
`src/engine/browser.ts`, which exports the engine's types and the few pure functions the browser needs
(tracing an output to the edits that moved it), so ExcelJS, JSZip and HyperFormula stay out of the
browser bundle. `src/shared` holds what both sides must agree on: the API contract
([`src/shared/api`](../src/shared/api), described below) and the few things both display the same
way (the app name and the names of the kinds of change). It imports neither the server nor the web
app, and the engine only through `src/engine/browser.ts`.

## Data model

The vocabulary maps onto Git and GitHub on purpose, but is written for people who do not use them.

| Term           | Git/GitHub analogue | What it is                                                                                               |
| -------------- | ------------------- | -------------------------------------------------------------------------------------------------------- |
| Workspace      | repository          | A set of files and the rules for merging into them: approvals required, checks required, the impact rule |
| File           | a file on `main`    | One workbook (.xlsx) or document (.docx). Its _Main_ is a line of versions                               |
| Version        | commit              | Immutable bytes, identified by SHA-256. On Main or on a draft                                            |
| Draft          | branch              | Starts from a version of Main (its _base_); each upload or browser edit adds a version (its _head_)      |
| Change request | pull request        | Asks to merge a draft into Main. Numbered per workspace                                                  |
| Review         | review              | Approve or request changes, bound to the SHA-256 of the head version at that moment                      |
| Comment        | review comment      | A thread on the request, optionally anchored to a cell or a paragraph                                    |
| Check          | CI check            | A rule run on every new head version (no new formula errors, no formulas typed over, ...)                |
| Merge record   | merge commit        | Every merge attempt: inputs, conflict decisions, writer used, self-check result, output impact           |
| Key output     | (none)              | A cell the team watches (IRR, DSCR). Followed through row and column changes to every version            |
| Event          | activity log        | Append-only record of everything that happened, shown on each page and in the evidence pack              |

```mermaid
erDiagram
  WORKSPACE ||--o{ FILE : contains
  FILE ||--o{ VERSION : "has (Main and drafts)"
  FILE ||--o{ DRAFT : has
  FILE ||--o{ KEY_OUTPUT : watches
  DRAFT ||--o{ VERSION : "adds"
  DRAFT ||--o| CHANGE_REQUEST : "proposed by (one open at a time)"
  CHANGE_REQUEST ||--o{ REVIEW : receives
  CHANGE_REQUEST ||--o{ COMMENT : has
  CHANGE_REQUEST ||--o{ CHECK_RUN : runs
  CHANGE_REQUEST ||--o{ MERGE : "attempts"
  VERSION ||--o{ REVIEW : "approved as"
  MERGE ||--o| VERSION : "creates on Main"
```

A version of Main has `draft_id = NULL`; a version on a draft has the draft's id. A merged version
also records the request it came from (`change_request_id`) and both parents (`parent_id` is Main
before the merge, `merge_parent_id` the draft head), the same shape as a merge commit.

The tables are created by the migrations in
[`src/server/db/migrations/`](../src/server/db/migrations). Each table has one module in
[`src/server/db/tables/`](../src/server/db/tables) holding its row type and every query on it; no
other code writes SQL. `Db` in [`src/server/db/index.ts`](../src/server/db/index.ts) opens the
database, brings it up to date and gathers the tables (`db.versions.mainOf(fileId)`,
`db.reviews.dismissApprovals(crId, reason)`).

## Storage

**Metadata** is SQLite through Node's built-in `node:sqlite` (Node 22.13 or newer), so there is no
native module to compile. The database is in `data/countersign.db` (`COUNTERSIGN_DATA` moves the
folder; see [configuration](configuration.md)). It runs in WAL mode, so readers do not wait for the
writer, with foreign keys on and a busy timeout of five seconds.

**Migrations** ([`src/server/db/migrate.ts`](../src/server/db/migrate.ts)) are numbered 1 to n and
applied in order when the server starts, each in one `BEGIN IMMEDIATE` transaction, and recorded by
number and name in `schema_migrations`. Taking the write lock first, and checking inside it whether
the migration is recorded, lets two processes open one data folder at once: the second waits and
then finds the work done. A migration that rebuilds a table (create, copy, drop, rename: how SQLite
changes a `CHECK` or a column) sets `foreignKeys: 'off'`; foreign keys are then off while it runs
and `PRAGMA foreign_key_check` must find nothing before it commits. Migrations only move forward: a
migration is never edited once released, and a database that a newer version (or a build whose
migration of the same number has another name) has upgraded is refused rather than changed.
Migration 1 is the schema of the proof of concept exactly, so a database it made (schema version 2)
is adopted as it is. An id the audit log can name is never given to a second row: SQLite would give
a deleted row's id again, so the tables rows are deleted from (sessions, API tokens, invitations,
reset links) have `AUTOINCREMENT` ids, people have random ones, members are named by workspace and
person, and a test fails if code deletes from any other table with integer ids that the log can
name. The audit log's own ids are `AUTOINCREMENT` too.

**File contents** are stored by the SHA-256 of their bytes (`data/blobs/ab/cdef...`). The database
only ever refers to a hash. This makes versions immutable by construction, de-duplicates identical
uploads, and lets the evidence pack identify every file by a hash anyone can recompute. The
[`BlobStore`](../src/server/blobs/blob-store.ts) interface stores, reads, lists and collects them;
[`DiskBlobStore`](../src/server/blobs/disk-blob-store.ts) keeps them in the data folder, writing each
to a temporary file and renaming it so a reader never sees half a file, and refusing any name that is
not a hash.

**Uploads are streamed** (D3): multer hands each file's stream to a storage engine
([`uploads.ts`](../src/server/api/uploads.ts)) that writes it to `blobs/staging/` and hashes it on
the way, so a request never holds a whole file in memory. An engine worker reads the staged file;
only a readable one is adopted into the store, by a rename on the same disk. Whatever a request
stages and does not adopt is deleted before its answer is sent, or when its connection closes.

**Collection** ([`collect.ts`](../src/server/blobs/collect.ts)) runs hourly: a stored file no
version refers to is deleted once a day has passed since it was last stored (a returned copy waits
there until its person makes a draft of it), and a staged file after an hour. Storing the same bytes
again touches the file, and collection moves a file aside before deleting it and puts it back if it
was touched meanwhile, so an upload racing the collector keeps its bytes.

**Derived data** is kept apart from records. `diff_summaries` stores the counts and one-line summary
of a diff per pair of blob hashes, so lists of requests and versions can say "4 formulas changed · 2
rows inserted" without parsing every file; it can be deleted at any time and is rebuilt on demand.

## The workflow layer

[`src/server/workflow/`](../src/server/workflow) holds the rules, one concern per file, as plain
functions of a shared core (database, blob store, record lookups, engine work, results cache, log):

| File                 | Concern                                                                         |
| -------------------- | ------------------------------------------------------------------------------- |
| `records.ts`         | Typed lookups (a missing id becomes a 404) and the event log                    |
| `results.ts`         | Results of engine work (diffs, models as JSON, merge plans), cached by input    |
| `files.ts`           | Workspaces, files, and the checks every upload goes through                     |
| `drafts.ts`          | Starting drafts, adding versions (upload or browser edit), closing              |
| `comparisons.ts`     | Diffs between versions, stored summaries, following comment anchors             |
| `key-outputs.ts`     | Key outputs, their impact between two models, tracing moves to edits            |
| `change-requests.ts` | Opening, reviewers, reviews, comment threads, closing and reopening             |
| `checks.ts`          | Running checks on the head version and reading the latest results               |
| `merge-plan.ts`      | The three-way merge as a dry run, the file it would write, formula interactions |
| `merge-rules.ts`     | What blocks a merge: approvals, requested changes, checks, the impact rule      |
| `merge.ts`           | Writing, self-checking and committing a merge                                   |
| `history.ts`         | Locking and naming versions, "what changed since", "who last changed this"      |
| `copies.ts`          | Stamping downloads, placing a returned copy, turning it into a draft            |

`Workflow` in `index.ts` builds the core once and exposes these operations as methods; the API
routes, the seed scripts and the tests all go through it.

### From upload to merge

```mermaid
sequenceDiagram
  actor Author
  actor Reviewer
  participant API
  participant Workflow
  participant Engine
  participant Store as SQLite + blobs

  Author->>API: POST /drafts/:id/versions (file)
  API->>Workflow: addDraftVersion
  Workflow->>Engine: parse (refuse unreadable files)
  Workflow->>Store: put blob, insert version, move draft head
  Note over Workflow: if the draft has an open request:<br/>dismiss approvals of older versions, run checks

  Author->>API: POST /drafts/:id/change-request
  Workflow->>Engine: run checks on base -> head
  Reviewer->>API: POST /change-requests/:id/reviews
  Workflow->>Store: review bound to the head's SHA-256

  Author->>API: POST /change-requests/:id/merge (conflict decisions)
  Workflow->>Workflow: blockers: approvals, changes requested, checks, impact rule
  Workflow->>Engine: three-way merge base / Main / draft head
  alt Main has not moved since the draft started
    Workflow->>Store: the draft head becomes Main, byte for byte
  else Main has moved
    Workflow->>Engine: write merged file (patch Main's package, or rebuild)
    Workflow->>Engine: parse the written bytes, self-check against both sides (kept with the write: the preview ran it already)
    alt self-check fails
      Workflow->>Store: record refused attempt, Main unchanged (409)
    end
  end
  Workflow->>Store: new Main version, merge record, events
  Workflow->>Workflow: move key outputs onto the new Main version
```

Rules worth knowing:

- **Uploads are checked before they are stored**: the name must be `.xlsx` or `.docx` and match the
  file's kind, the bytes must start like a zip archive (which rules out old binary Office files and
  password-protected files), and the engine must be able to parse them. The upload limit is 100 MB
  unless `COUNTERSIGN_MAX_UPLOAD_MB` sets another.
- **An approval is of bytes, not of a request.** Each review names the version it was given to and
  stores its SHA-256. Whether it counts is worked out from the versions when asked
  ([`approvals.ts`](../src/server/workflow/approvals.ts)): it counts for the newest version only if
  it names it, or if _dismiss stale approvals_ is off and every version since is the author's.
- **Nobody approves their own work**: the author cannot review their own request, and an approval
  by anyone who added a version to the draft is shown but does not count, and the impact rule names one approver for large
  moves in a percentage key output (for example, more than 50 bps in levered IRR needs the managing
  partner).
- **A merge proves itself before Main moves.** The written file is parsed again and compared with both
  sides; any difference that neither side made, or any change of either side that is missing, refuses
  the merge and is kept as a refused attempt in the merge record. See
  [how the diff works](how-the-diff-works.md) for what is compared.

## The API

How to use it from a script, with a worked example, is in [the API guide](api.md).

**One contract.** [`src/shared/api/`](../src/shared/api) holds a zod schema for every endpoint: its
method and path, its parameters, query, body, uploaded files and response. Its
[README](../src/shared/api/README.md) explains the conventions. The server validates every request
against it before a handler runs, and in tests validates every response too, refusing any field the
schema does not declare (so a hash or an address cannot reach a client unnoticed); the web app uses
the same schemas' types, so a change to the API is a change to one file that both sides must then
satisfy.

**Routes as data.** [`src/server/api/`](../src/server/api) has one module per record type
(`workspaces.ts`, `files.ts`, `identity.ts`, `tokens.ts`, `invitations.ts`, ...), each a list of
`route(endpoint, permission, handler)` triples; the permission is described under
[who may do what](#who-may-do-what). A handler receives its parameters, query and body already
parsed and typed by the endpoint's schemas, and returns the response, or a `FileReply` for a
download.
[`route.ts`](../src/server/api/route.ts) mounts the list on Express, refusing two routes for the same
method and path, and [`index.ts`](../src/server/api/index.ts) gathers every group in one table, which
a test walks to prove each route is called.

**The commit is the outcome.** A write that has committed has happened, and its answer is
decided there:

- Every route that changes anything (any method but GET) makes its change one write, and says how
  (`writes` in [`route.ts`](../src/server/api/route.ts)). Most run in a transaction the route
  layer opens around the handler, which takes the write lock and must not wait on anything; an
  inner `immediate` joins it. A route that waits on work first (the engine, a password hash)
  settles its write instead, as below. Two routes store nothing: comparing two files, and a merge
  preview.
- What the answer and the record need is worked out before the commit and written in the same
  transaction as the write. The workflow's last write calls `settle` with what it wrote
  ([`request-context.ts`](../src/server/work/request-context.ts)), and the route's `onCommit` turns
  that into the answer, its success on the audit log and, under an `Idempotency-Key`, the answer
  kept for a retry, written whether or not the key's claim is still there. So there is never a write
  without its audit entry or its kept answer, and never a kept answer without its write.
- A route that waits (a password hashed, the engine working, a file stored) and then writes checks
  again, inside that write, whatever it read before the wait and relies on: `settle` checks the
  session or token it came with and the person's role, and each workflow checks its own (the
  password a sign-in was checked against, a reset link or invitation, a draft's newest version, a
  webhook as shown, the request's state). What changed refuses the write, and nothing of it is
  kept. [`waits.test.ts`](../tests/server/waits.test.ts) holds each such route at its last wait
  while each of those things changes; a route that waits with no row there fails it.
- Nothing after the commit can change the answer. What follows (the checks of a new version, key
  outputs moved to a merged version, an upload's staging file let go) runs through `afterCommit`:
  outside the request, so it is not cancelled with it, and logged rather than thrown when it fails.
  Checks that could not run are recorded as not run, which holds a merge until they are run again;
  key outputs not moved are found from the version they are anchored on, and the next merge moves
  them.
- From the first write step (`stillAllowed`, in the writing transaction) a client that goes away
  no longer aborts the request.
- A retry that finds its key's answer kept gets that answer. A claim on a key is let go in a
  `finally` on every other path; one left by a process that stopped (it names its process start)
  is let go when met, and at start-up.

[`after-commit.test.ts`](../tests/server/after-commit.test.ts) breaks each step after the commit,
for every route that keeps its answer, and checks all four.
[`one-write.test.ts`](../tests/server/one-write.test.ts) takes every route from the router: each one
that changes anything must say how it makes its change one write, and the suites that reach every
route are run again with the audit log failing inside each change, which must then answer 500 and
leave nothing written.

**A read never fails because an act would be refused.** Engine work a read meets (a merge over its
budget, a file over a limit lowered since, a worker that stopped, a task out of time) is caught in
[`read-refusals.ts`](../src/server/workflow/read-refusals.ts) and said where that work would show,
as a `Refusal` (`too_large` or `unreadable`, which hold; `timed_out` or `not_checked`, which
asking again tries again). The page then offers no
merge, and shows the draft's own changes. Only the server's refusals are caught; what is the
asker's (a request they may not see) is refused as ever. The acts, the merge preview and the merge,
answer the refusal itself. [`read-refusals.test.ts`](../tests/server/read-refusals.test.ts) takes
every GET route from the router and puts a request in each of those states: every read that
touches it must answer 200 and say so, and a route that does not touch it is named there with why.

**One error shape.** Every failure under `/api` is JSON: `{ "error", "code", "requestId" }`, plus
`fields` (what was wrong with each part of the request), `blockers` (what stopped a merge) or
`conflicts` (decisions still missing) where they apply. `code` is one of a short list
(`invalid_request`, `not_found`, `conflict`, `too_large`, ...), each with one HTTP status. An
unexpected error is logged with its type and stack and answered with a generic message and the
request id, so a person can quote the id and the operator find the line.

**The OpenAPI document** is generated from the contract
([`api/openapi.ts`](../src/server/api/openapi.ts)): every endpoint, its parameters and its
schemas as JSON Schema, with long shapes used more than once written once under `components`. It is
served at `/api/openapi.json` and kept in [`docs/api/openapi.json`](api/openapi.json) by
`npm run openapi`; a test fails when that copy is stale, and another that the document describes
every route the server mounts.

**The log** is one JSON object per line on standard output: one line per request with its id, who
made it, the route's pattern (never the URL), the status and the time taken.
[Configuration](configuration.md#the-log) lists the fields.

## Identity

[`src/server/auth/`](../src/server/auth) decides who is making each request; the route layer asks it
before reading anything else of the request, an upload included.

**Who is asking**, in this order: an API token in `Authorization: Bearer csk_<id>_<secret>`; the
session cookie; in demo mode only, the demo's visitor; otherwise nobody. Any other
`Authorization` header is a 401. Each endpoint in the contract declares its access: `public`,
`user` (a person, by session or by a token whose scope covers the method: `read` for GET, `write`
for everything) or `session` (a person in a browser; tokens are refused, so a leaked token cannot
make more tokens, end sessions or change a password). A public endpoint that changes something
(setup, sign-in, accepting an invitation, reset links) refuses tokens as well.
What a person may then do is the policy's, below.

**Accounts.** While no one is an administrator, `GET /api/instance` says `setupRequired` and the
setup page creates the first; `countersign user create --admin` closes it too. Setup hashes the
password first, then checks again and inserts inside one `BEGIN IMMEDIATE` transaction, so two at
once make one administrator. There is no open sign-up: after that, accounts come from invitations
or from an operator (`countersign user create`). Passwords are hashed with scrypt (N = 2^17, r = 8,
p = 1, a salt per password), the parameters stored with each hash so a later increase rehashes at
the next sign-in; at most two hashes run at once. Sign-in derives a key before it looks at whether
the account exists, against a decoy hash when there is no password, so a wrong address and a wrong
password get the same answer after the same work.

**Sessions.** Signing in sets an opaque 256-bit token in an `HttpOnly`, `SameSite=Lax` cookie,
`Secure` and named `__Host-countersign_session` when the app is served over HTTPS. The database
keeps only the token's SHA-256. A session ends after 14 days unused or 30 days in all
(configurable), when its person signs out or ends it from their list, and, for every other session,
when they change their password. A reset link, `countersign user reset-password` and
`countersign user sign-out` end every session and every API token of the person. Every sign-in
starts a new token. Ended sessions are deleted hourly.

**API tokens** (`csk_<id>_<secret>`) are shown once, stored as hashes, and carry a scope, an optional
expiry and the time they were last used. A token acts as its owner, never with more access.

**Other sites.** A request that changes something and was not authenticated by an API token must
come from the app itself: `Sec-Fetch-Site: same-origin` (or `none`), or, from a browser too old to
send that, an `Origin` equal to the origin of `COUNTERSIGN_BASE_URL` (or the request's own when
that is unset). The base URL is parsed once at start-up and kept as its origin, as a browser writes
it. A request with neither header is not from a browser and is let through: no other site can make
it on a person's behalf. The check runs in the route layer after authentication, so the exemption
follows how a request was authenticated, not what its headers say. CORS stays off.

**Limits on attempts** ([`rate-limit.ts`](../src/server/auth/rate-limit.ts)) are counted in memory,
by network address (an IPv6 address by its /64), by account, or both: failed sign-ins (10 per
account from one address, 100 per account and 30 per address in 15 minutes), setup, password
checks, asking for reset links and using them (apart), invitation links, invitations sent. Over a
limit the answer is 429 with `Retry-After`. Each limit holds at most 10,000 keys, forgetting ended
windows first and then the oldest, and ended windows are swept every minute; what that leaves an
attacker is in [security](security.md#limits-on-attempts).

**Links.** Invitations (seven days) and password resets (24 hours) are links whose token follows a
`#`, so it never reaches a server log or a `Referer`; each works once. A reset is claimed (its row
deleted) before the new password is hashed, and an invitation is read again inside the transaction
that accepts it, so two uses at once get one success and one refusal. Without email the link is
given to the inviter, or printed by `countersign user reset-password` for the operator to pass on.

**Demo mode** (`COUNTERSIGN_DEMO=true`, set by `npm run demo`, `npm run dev` and the hosted demo)
needs no sign-in. A request without a session acts as the first sample person, and
`POST /api/demo/sign-in {"userId"}` gives the browser a session as another one, which is how the
menu of people works and how scripts and the browser suite become a sample person. The sample
people are the ones the demo's seed made (`users.sample`), never inferred from a missing password.
Setup, password sign-in, password changes and resets, invitations, changes to members, API tokens
and session lists answer 403 in the demo; the demo's routes (`src/server/demo/`) are mounted only
in it, and the administrator's only outside it. The seed gives the sample people roles in each
workspace.

A database is the demo's or a real instance's for life: the seed marks the demo's
([`src/server/demo/data.ts`](../src/server/demo/data.ts), the `instance` table) and gives it the
demo's public stamp key, which no unmarked database can be given. `openServices` refuses a database
of the wrong kind for the mode, demo mode never creates one, and a start outside demo mode ends the
sessions and tokens of anyone without a password ([security](security.md#demo-mode)).

**Operator commands** ([`src/server/cli.ts`](../src/server/cli.ts)): `countersign serve`, `migrate`
and `user list | create | reset-password | sign-out | set-role`, reading the same settings as the
server. Only `serve` and `migrate` create a database; the others refuse a data folder without one,
so a mistyped `COUNTERSIGN_DATA` is an error, not a new empty instance. The user commands and the
administrator's routes call the same functions
([`admin.ts`](../src/server/auth/admin.ts)), so both are recorded in the audit log alike.

### Who may do what

**The policy** ([`policy.ts`](../src/server/auth/policy.ts)) is D8 as a table, each workspace action
(`read`, `comment`, `review`, `contribute`, `merge`, `manage`, `administer`) and the roles that
may do it, and one function, `can(actor, action, resource)`, with `decide` saying why not. The
actor is a person, their instance role and their role in each workspace. The resource is the
instance, or a workspace, or a draft or change request in one together with its author. Two rules
sit beside the table: `contribute` on someone else's draft or change request needs what `manage`
needs, and `merge` is owners' alone in a workspace that says so.

**Each route declares its permission** ([`access.ts`](../src/server/api/access.ts)): public, signed
in (about yourself), an instance action (`create-workspace`, `administer-instance`), or a workspace
action on the thing its path names (`draftAt()`, `changeRequestAt()`, `versionAt('a', 'b')`...).
The route layer's guard parses the path's parameters, finds each thing and its workspace, and asks
the policy, all before the query or body is read. A non-member gets the 404 the workflow gives for
a missing thing, in the same words; a member without the role gets 403 and the reason. The handler
gets what was found (`ctx.found`) and the person as the policy sees them (`ctx.who()`), from which
each page's `access` (your role and the actions it allows there) is made. Two tests hold this:
[`roles.test.ts`](../tests/server/roles.test.ts) walks every route (each has a permission; each
route under a workspace's things looks up the kind of thing its path names, and every id in the
path), then calls every route in a workspace as each role, an outsider and an administrator through
the real route layer with handlers that do nothing, against D8's table written out again.

**Members** ([`members.ts`](../src/server/auth/members.ts)): the creator of a workspace owns it;
others join by invitation (keeping the higher role if they were already in) or by an administrator
claiming it. Demoting or removing the last owner is refused inside the transaction that would do
it. Reviewers and the impact approver must be members who can review.

**The audit log** ([`audit.ts`](../src/server/auth/audit.ts), table `audit_events`, migration 4) is
written where each event happens: the account functions, which see the client, record sign-in,
setup and passwords; handlers record the rest through `ctx.audit()`, which adds the person, the
address and the request id (`Client.requestId`). Triggers make the table refuse `UPDATE` and
`DELETE`; it names people and things by id and by their name then, without foreign keys, so nothing
done later can stop an event being kept. Administrators page it newest first by id and export it as
CSV, oldest first, in batches.

## Engine work and caching

**The request thread never runs the engine** (D12). Reading a file at the limits can take more than
a gigabyte and many seconds, which in the thread that answers requests would stall everyone. Every
piece of engine work is a named task ([`src/server/work/tasks/`](../src/server/work/tasks)) run by a
pool of worker threads ([`pool.ts`](../src/server/work/pool.ts), on piscina). A task names its
files by content hash; the worker reads them from the blob store itself, and sends back plain data.
Models and diffs come back as JSON bytes, moved between threads rather than copied, and the API
splices them into its answer (`RawJson` in [`route.ts`](../src/server/api/route.ts)), so the request
thread never parses or serialises them. A lint rule refuses an engine import (other than types and
the engine's pure modules) anywhere in `src/server` outside the tasks.

Each worker's heap is capped (`resourceLimits`), at the 1,280 MB the engine's benchmarks show
every operation fits in, plus its own model cache. A file that still needs more stops that worker
alone: the request is refused as too large (`413`), and a new worker takes its place. A task past
`COUNTERSIGN_TASK_SECONDS`, counted from when it starts, not from when it was queued, is stopped
the same way but refused as `timed_out` (`503`): time depends on how busy the machine is, so
asking again may work, where a limit on files holds. Tasks
wait in the server for a worker, one line per person within one per workspace, and start in turn
across workspaces, then people; no workspace runs on every worker. When more wait than
`COUNTERSIGN_TASK_QUEUE`, a workspace holding its share of the queue is answered `429` with
`Retry-After` and others still get in; at twice that, everyone is answered `503`, except a
workspace or person with nothing waiting, up to four times. Lines and workspaces go by the person
responsible ([`responsible.ts`](../src/server/auth/responsible.ts)): an account invited by a member
by the root of who invited whom, a workspace a member created by its creator's root, so accounts
and workspaces one person makes share one turn. The API works this out for each request
(`engineOwner` in [`api/index.ts`](../src/server/api/index.ts)); in the demo, a visitor's work
counts with everyone else's at their address.
A refusal from the engine (a file past a limit, a file it cannot read) crosses back as a code and a
message in the server's words; any other failure crosses back as its type and stack frames only,
never its message, which could quote the file. Scripts and tests run the same tasks in their own
thread ([`inline.ts`](../src/server/work/inline.ts)), through the same structured clone.

**Two caches, both bounded by bytes** (D13). Each worker keeps parsed models and merge results by
content hash (`COUNTERSIGN_MODEL_CACHE_MB`), so a change request page that needs the same three
models several times parses each once. The request thread keeps finished results by task and
arguments (`COUNTERSIGN_CACHE_MB`), so a second visit asks no worker at all. Every key names its
inputs by hash, so an entry is never stale. A stored version is named by its hash and, when the app
wrote it without recalculating some formulas, the list of those cells kept with the version
([`model-ref.ts`](../src/server/work/model-ref.ts)). The worker marks them on the model it loads, so
every diff, check, merge, page and evidence pack made from that version knows which values may be out
of date, and two versions with the same bytes but different lists never share an entry; the budgets only bound memory, least recently used going
first. On start the server prepares every open change request in the background.

**Lists are paged by key.** Each list that grows with use (a person's workspaces, a workspace's
files and change requests, a file's versions and drafts, a change request's timeline) has an
endpoint taking `?limit=` and `?cursor=`; a page that embeds such a list carries its first hundred
items and the cursor of the rest (`…NextCursor`). A cursor is the key of the last item, so a page
costs the same however deep it is. Every query has an index (migration 5); a test records the
queries the broadest suites make and fails on any that reads a whole table.

## Copies that leave and come back

Files are emailed to lenders and counterparties and come back edited.
[`copies.ts`](../src/server/workflow/copies.ts) handles both directions. Every download is stamped
with the version it came from (file, version, label, the SHA-256 of the stored bytes, who downloaded
it and when), in a custom document property (`docProps/custom.xml`, written by
[`engine/stamp.ts`](../src/engine/stamp.ts)), signed with an HMAC under the installation's own key
(kept in the `instance_keys` table, made at random on first use; only the demo's database is given
the demo's public key). A returned copy's stamp is reported as
`verified` only when its HMAC matches, so an edited or forged stamp shows as unverified. An uploaded copy is placed on the version its stamp
names, but only if that version belongs to this file and still has the same bytes. Without a valid
stamp, the copy is compared with every stored version of the file and placed on the most similar one,
and the page says it is a guess and how similar. Either way it can be opened as a draft from that
version, so the change request shows only what changed in the copy, not what Main did since.

![A returned lease recognised from its stamp, ready to open as a draft from the version that was sent](images/returned-copy.png)

## The evidence pack

[`evidence.ts`](../src/server/evidence.ts) assembles, for one change request, the record an auditor or
model validator asks for: the reason, the base, head and merged files by SHA-256, every input and
formula change (or paragraph change), the impact on key outputs and which rule it triggered, who
authored and who approved which exact version, the checks, each conflict and its decision, the
self-check, and the audit trail. Everything in it comes from stored records and stored files. It is
served as a printable page (`/cr/:id/evidence`) and as JSON (`GET /api/change-requests/:id/evidence`).

![The evidence pack of a merged change request](images/evidence-pack.png)

## Checks

A check is a pure function from (base model, head model, diff) to passed, failed or neutral with
findings ([`src/engine/checks`](../src/engine/checks)). Workbooks have three: no new formula errors,
no formulas replaced by typed numbers, balance checks equal zero. Documents have two: no unfilled
placeholders, section references are valid. They run in the server's process
([`workflow/checks.ts`](../src/server/workflow/checks.ts)) on every new head version; a check that
throws counts as failed, and says so in its summary. A check that needs recalculated values on a
file too costly to recalculate (D14) reports that it did not run (`not-run`), with the reason as its
summary. Where a workspace requires checks to pass, a check that failed or did not run blocks the
merge, and the blocker gives its reason; an owner who accepts a file that cannot be checked turns
the requirement off for the workspace. Lists count both (`checks.failed`, `checks.notRun`).

Other systems report checks too (D20): `POST /change-requests/:id/checks`, with an API token of an
editor or owner, names a check and its result for the head version; a later report of the same name
replaces it, and one for an older version is kept but no longer counts. **At merge time** the
merged file is read back from the bytes written and compared with Main: "Nothing is lost in
writing" runs on that pair. Its result, what the merged file does not hold (`lost`: parts a rebuild
dropped, and draft changes the merge could not carry, with either writer) and the formulas
written with their old values (`notRecalculated`) are kept in the merge record and the evidence
pack, and where checks are required a failure blocks the merge.

## Working together

The workflow writes an event for everything that happens; two listeners turn events into work in
the same transaction ([`background.ts`](../src/server/background.ts) starts them):

- **Notifications** ([`notify/notifications.ts`](../src/server/notify/notifications.ts)): one row
  per person per event (asked to review, a review, a comment, a reply, a mention, a merge, a close,
  a check that failed or did not run), and an email queued in the outbox for those who want one.
  A sender sends the outbox in the background, retrying failures.
- **Webhooks** ([`webhooks/`](../src/server/webhooks)): one delivery per active webhook that wants
  the event, its payload fixed when it is queued. A sender polls for due deliveries, claims each
  for one try, posts it signed, and records the answer; a ping or a redelivery wakes it at once.

Review rules (D21) live with the file and the workspace: a file's default reviewers are asked on
every change request opened on it, and lose that place when they leave or become viewers. Lists of
change requests are filtered by status, title words, author, reviewer and file, in one workspace or
across all of yours. Each background part stops after requests have drained and before the database
closes.

## The web app

React 19 with React Router. Most pages load from one API endpoint that returns everything they show
(the change request page adds a second for the diff, the merge page one per set of decisions). The
routes are stable and linked from the README:

| Route                               | Page                                                   |
| ----------------------------------- | ------------------------------------------------------ |
| `/`                                 | Workspaces, and one example request per kind of change |
| `/compare`                          | Compare two files without storing them                 |
| `/w/:id`                            | A workspace: files, change requests, activity, rules   |
| `/f/:id`, `/f/:id/since/:vid`       | A file: Main, history, drafts; "what changed since"    |
| `/d/:id`, `/d/:id/edit`             | A draft; the in-browser editor                         |
| `/cr/:id`, `/cr/:id/changes`        | A change request: conversation, and the diff           |
| `/cr/:id/merge`, `/cr/:id/evidence` | Conflict resolution; the evidence pack                 |
| `/v/:id`                            | One version, read-only                                 |

The diff views render the engine's models and diffs directly: a sheet grid with every changed cell
coloured by kind, and an inline or side-by-side redline for documents.

## Project layout

```text
src/engine/        file engines: parse, diff, merge, write, recalculate, checks (no web, no database)
  xlsx/            workbooks
  docx/            documents
  common/          alignment and helpers both engines use
  checks/          check definitions
src/server/        Express server: serve.ts runs it, app.ts builds it, config.ts reads settings,
                   cli.ts has the operator commands, backup.ts backs up and restores,
                   evidence.ts builds and signs evidence packs
  api/             the route table, one module per record type
  http/            what every request passes through: security headers, the host check, no-store,
                   and the health probes
  auth/            who is asking: passwords, sessions, API tokens, invitations, limits, the cross-site check
  workflow/        the rules: drafts, change requests, reviews, merge, history
  work/            engine work: the worker pool, the tasks it runs, and how they name files
  db/              the database: connection, migrations, one module per table
  blobs/           where file contents live
  notify/, mail/   notifications, and the outbox that emails them
  webhooks/        webhook deliveries: queue, signing, sending
  demo/            the demo's routes: becoming a sample person, sample files and sample edits
src/web/           React app (pages, components)
src/shared/        the API contract (api/) and names both sides display
src/cli/           the countersign command: the file commands (diff, merge, stamp, verify-evidence)
                   need no server; bin.ts adds the operator commands, loading the server only for them
tests/             unit and integration tests (Vitest), one folder per area: engine/, server/, web/, cli/
scripts/           seed data, start, demo and build, the browser test suite, developer tools
examples/          sample files to upload in the demo (see development.md)
deploy/vercel/     build and entry point of the hosted demo
Dockerfile         the container image; docker-compose.yml runs it with a volume for the data
```
