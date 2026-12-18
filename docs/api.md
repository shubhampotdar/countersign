# The API

Everything the app does goes through a JSON API under `/api`, and scripts can use the same API. This
page covers how to sign in, how answers and errors look, and one worked example from upload to a
change request. The full reference is the OpenAPI 3.1 document. A running server serves it at
`/api/openapi.json`, and the repository keeps a copy in [`docs/api/openapi.json`](api/openapi.json).
How the contract is built is in [architecture](architecture.md#the-api).

## Signing in from a script

Use an API token. Make one in the app's settings, under API tokens, or with `POST /api/me/tokens` from a
signed-in browser session. A token is shown once, when it is made, and looks like
`csk_<id>_<secret>`. Send it on every request:

```text
Authorization: Bearer csk_…
```

A token acts as you, never with more access, and has one of two scopes:

- `read` can only read.
- `write` can do everything you may do in the workflow: files, drafts, change requests, reviews,
  merges and checks.

Neither scope can change who has access or what the rules are. That means members, invitations,
tokens, sessions, passwords, workspace settings, key outputs, webhooks and administration. Those
need a browser session. In the contract they are marked `access: 'session'`, and a token gets 403
for them. A malformed or unknown `Authorization` header gets 401; it is never ignored.
[Security](security.md#api-tokens) gives the reasons.

## Answers

- Bodies are JSON (`content-type: application/json`), except uploads, which are
  `multipart/form-data` with the file in a part named `file`.
- A JSON answer of 16 KB or more is sent gzip-compressed (`Content-Encoding: gzip`) to a client
  whose `Accept-Encoding` takes gzip, and as it is to one that does not. A long document's answers
  are as long as its paragraphs, not its file: thousands of paragraphs pack into a .docx of a few
  tens of kilobytes and read out to megabytes of JSON, which compress to about the file's size.
- A body refuses any field it does not declare, with a 400 that names the field. A misspelt field is
  never silently ignored. A 400 `invalid_request` names the first 50 problems in `fields`, each
  field's path clipped to 200 characters, and `fieldCount` says how many there are in all.
- Ids are numbers, except people's ids, which are short strings. Times are ISO 8601 in UTC.
- Lists that grow with use are paged. They take `?limit=` (1 to 200, 50 by default) and `?cursor=`,
  and answer `{ items, nextCursor, users }`. Pass `nextCursor` back for the next page; it is `null`
  on the last page. `users` maps the id of every person the page mentions to their name, so you
  need no second request to show who did what.
- Every answer is `Cache-Control: no-store`.
- No answer grows with the length of the text in a file or with the number of a merge's conflicts
  (`src/shared/api/bounds.ts`). A text value in a conflict, a change or an evidence entry shows at
  most 2,000 characters, the last an ellipsis, and what holds it says `clipped: true`. The
  merge preview shows 50 conflicts at a time (`conflictsFrom` in the body, with `conflictCount`
  and `decided` in the answer). `GET /api/change-requests/{id}/conflicts/{conflictId}` gives one
  conflict whole: as Main and the draft stand while the request is open (`state: "open"`), or as
  the merge decided it (`state: "merged"`). A decided conflict, there and in the evidence, names its
  `decision` (the option's key, or `custom:` and what was typed) and `decisionLabel`, the chosen
  option's label as the card showed it (absent for a typed value and from merges before it was
  kept). The evidence pack shows the first 200 entries of each
  list, and `cut` gives how many each cut list has. The rest of a list is read 200 entries at a
  time: `GET /api/change-requests/{id}/evidence/list?section={key of cut}&from=200` answers
  `{ section, from, count, entries, hashes, clipped }`, the entries clipped as the pack's are, so
  every entry can be read. The signed pack vouches for all of them: beside each count in `cut`,
  `cutDigests` gives a SHA-256 of the whole list. An entry's hash is the SHA-256 (lowercase hex) of
  its canonical JSON (RFC 8785, as the signature uses), whole, never clipped. An entry's line is its
  hash; for an entry shown clipped, its hash, a space, and the hash of the entry as shown (clipped,
  with `clipped: true` where the list marks it). A list's digest is the SHA-256 of its entries'
  lines in order, joined by a newline. Each page gives its entries' hashes (`hashes`) and which
  entries are shown clipped (`clipped`, indexes in the page), so the pages of a list can be checked
  against the digest: every entry not clipped against its hash, every entry clipped as shown through
  its line, and all the lines against the digest (`checkEvidenceList` in
  `src/shared/api/evidence-digest.ts`). The whole text of a clipped entry is not in the page; its
  hash is.
- A change request's diff (`GET /api/change-requests/{id}/diff`) and what changed since a version
  (`GET /api/files/{id}/since/{vid}`) send a workbook's diff alone, never the two workbooks; a
  document's comes with both documents (`before`, `after`). A workbook's comparison is drawn from
  windows and traces, as below. `GET /api/versions/{id}` gives a version's details alone (its
  number, tag, author, size), as `/view` gives them, without its contents.
- A page need not hold a whole workbook. `GET /api/versions/{id}/sheet-window?sheet=&row=&rows=&col=&cols=`
  answers some rows and columns of one sheet (rows and columns count from 1; at most 500 rows,
  200 columns and 20,000 cells at once; the first sheet from its top left by default). It gives
  the cells there in the engine's own shape, their texts clipped, with the notes, column widths
  and merged ranges that reach into the window. It also gives the sheet's size and every sheet's
  name and size, for tabs and scroll bars. The window stops at the sheet's end, and `window`
  says what was given. When it cut a text, `clippedCells` names the cells whose value, formula,
  display text or rich text was cut, and `clippedNotes` those whose note was, each `row:col`.
  `GET /api/versions/{id}/cell-text?sheet=&row=&col=` answers one of them with nothing cut:
  `{ cell, note, noteAuthor }`, the cell in the window's shape (null for a cell holding only a
  note), each text whole up to 32,767 characters, Excel's own cap (`clipped: true` only for a
  formula or note another program wrote longer). A page copying cells reads each cut one this way
  first, so it never pastes cut text as if whole. A sheet not there, a cell past its end or one
  holding nothing is 404. `GET /api/versions/{a}/trace/{b}?side=new&sheet=&r=&c=` follows formulas
  from one cell of the comparison of two versions of a workbook, as the diff view's cell details
  do. For a recalculated cell, it gives the edits that moved it (`movedBy`). For an edited cell,
  or an inserted or deleted row or column, it gives the key outputs it feeds (`feeds`).
  `side=old` asks of a cell of `a`. Each list shows its first 200 entries, with `movedByCount`
  or `feedsCount` when there are more. `trace` is null when the cell has nothing to follow.
- A workspace's `combineWords` (`PATCH /api/workspaces/{id}/settings`, on by default) says whether,
  in a merge of Word documents, two edits to different sentences of one paragraph are combined,
  both kept and named in a notice, or each such paragraph is a conflict to decide (two edits to one
  sentence always are). Every merge, merge preview, merged-file diff and rebase of the workspace
  follows it as it stands when asked. A merge preview lists the paragraphs combined (`combined`:
  where each is in the merged file and its text, the first 200, with `combinedCount` when there
  are more), and a merged-file diff gives where they are (`combined`, the first 10,000, with
  `combinedCount` when there are more). The
  evidence of a document's merge says which way it went (`merge.combineWords`); it is absent for a
  workbook, and for a merge recorded before it was kept.
- A merge, a merge preview, a merged-file diff and a rebase take at most 100,000 decisions in `resolutions`: past
  that, one problem says how many were sent, before any is read.
- A merge preview may be sent `held`, up to 100,000 ids of decisions a page holds but does not
  send. It answers `gone`: the ids among those and the decisions sent that are no conflict of this
  merge any more, because Main or the draft moved. They refuse nothing. `gone` names the first
  1,000 of them, sent ones first, and `goneCount` how many there are; once a client drops those,
  the next preview names the rest.
- No route under `/api` answers `HEAD`. On a path a route has, it gets 405 with no body and an
  `Allow` header naming the methods that path takes; on any other path, 404 `not_found`. Nothing is
  done either way (a `HEAD` answered as a `GET` could record an export nobody received).
- Wherever an answer counts what a comparison found (`counts` on a draft, a change request, the
  lists and the versions, and `whatChanged.changes` in the evidence pack), `counts.changes` is the
  number of entries the comparison lists. It counts:
  - every sheet added, removed or renamed;
  - every cell changed, recalculated ones included;
  - every row or column inserted or deleted, empty ones too;
  - every other item (names, notes, rules, tables, headers and footers, ...), or every paragraph
    changed (a move once);
  - every line of `alsoDifferent` (what else differs, such as column widths).

  It is the engine's own count, the same in every place, and it is 0 only when the summary is
  "No changes". The kind-by-kind counts beside it (`input`, `rowsInserted`, ...) break part of it
  down.

  Every other number of a comparison is the engine's too, and each is always there (the schemas
  `WorkbookCounts`, `SheetCounts` and `DocCounts` in `src/shared/api/engine.ts`): the groups a
  page shows (`edits`, `formulaOnly`, `linesInserted`, `linesDeleted`), rows and columns added
  past the end of the data (`rowsAdded`, `colsAdded`, apart from those inserted), `items` and
  `alsoDifferent`, and on each sheet its own `changes`. Show them as they are; there is nothing
  to add up. A merge preview's `stats` (`fromMain`, `fromBranch`, `both`, and rows or paragraphs
  inserted and deleted) are the engine's as well, and null while Main has not moved, when merging
  takes the draft as it is.

## Errors

Every failure is JSON with the same shape:

```json
{
  "code": "conflict",
  "error": "Another version was added to this draft since you started, so this was not saved. Open the newest version and make the change again.",
  "reason": "head_moved",
  "requestId": "ee79470a26a37a42"
}
```

`error` is written for a person: what happened and what to do next. `requestId` is in the server's
log line for the request, so quote it when you report a problem. Branch on `code`, never on the
words:

| `code`                 | Status | Meaning                                                                                                                                                                                                                                                                                                          |
| ---------------------- | ------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `invalid_request`      | 400    | The request is wrong; `fields` says what was wrong with each part.                                                                                                                                                                                                                                               |
| `unauthenticated`      | 401    | Not signed in, or the token is unknown, expired or revoked.                                                                                                                                                                                                                                                      |
| `forbidden`            | 403    | Signed in, but your role or your token's scope does not allow this.                                                                                                                                                                                                                                              |
| `not_found`            | 404    | It does not exist, or it is in a workspace you are not in. The two look the same.                                                                                                                                                                                                                                |
| `conflict`             | 409    | The state changed or a rule refused it; `reason` says which (see below).                                                                                                                                                                                                                                         |
| `signed_in_as_another` | 409    | The request said it acts as someone who is not signed in here ([who a tab acts as](#who-a-tab-acts-as)). Nothing was done.                                                                                                                                                                                       |
| `key_reused`           | 422    | An `Idempotency-Key` sent before with a different request ([asking again](#asking-again)).                                                                                                                                                                                                                       |
| `file_kind_mismatch`   | 422    | The upload's main part has another content type than the file's extension takes: a macro workbook onto an .xlsx file, a plain one onto an .xlsm, a template, add-in or macro document, or a new file named as another kind. `extensions` names both (`other` for a type no Office kind has). Nothing was stored. |
| `too_large`            | 413    | An upload or a file past a limit ([configuration](configuration.md)).                                                                                                                                                                                                                                            |
| `rate_limited`         | 429    | Too many attempts. `Retry-After` says how many seconds to wait.                                                                                                                                                                                                                                                  |
| `internal`             | 500    | A fault in the server. The message is generic; the log has the details under `requestId`.                                                                                                                                                                                                                        |
| `unavailable`          | 503    | The server is busy or stopping. `Retry-After` says when to try again.                                                                                                                                                                                                                                            |
| `acting_as_required`   | 428    | A browser asked for a download or an evidence pack without saying who its tab shows ([who a tab acts as](#who-a-tab-acts-as)). Nothing was done.                                                                                                                                                                 |
| `timed_out`            | 503    | Engine work ran out of the time one task may take. It depends on how busy the server was: asking again may work.                                                                                                                                                                                                 |

A 409 always carries a `reason`:

| `reason`               | What to do                                                                                                                                                                                                                          |
| ---------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `head_moved`           | The draft has a newer version. Read it, then make your change again on top of it.                                                                                                                                                   |
| `main_moved`           | Main changed since the merge was previewed. Preview the merge again.                                                                                                                                                                |
| `changed_since_shown`  | What you changed (reviewers, workspace settings, a webhook) was changed by someone else since you read it. Read it again and redo your change.                                                                                      |
| `in_progress`          | The first request with this `Idempotency-Key` is still running. Ask again shortly for its answer.                                                                                                                                   |
| `request_not_open`     | The change request is closed or merged.                                                                                                                                                                                             |
| `draft_not_active`     | The draft is merged or closed.                                                                                                                                                                                                      |
| `copy_expired`         | The copy's token was used already or has expired. Upload the copy again.                                                                                                                                                            |
| `merge_blocked`        | The rules refused the merge. `blockers` lists each reason.                                                                                                                                                                          |
| `unresolved_conflicts` | Both sides changed the same thing. `conflicts` lists the first 50 that still need a decision, clipped as the preview clips them; `conflictCount` says how many still do.                                                            |
| `self_check_failed`    | The merged file failed its self-check. The message names the first three problems and what to do; `residue` has the first 20, and `residueCount` how many when there are more. The merge preview shows the same words as a blocker. |
| `already_exists`       | A name, account, membership, lock or open change request that exists already. Reopening a change request while another is open on its draft is refused this way.                                                                    |
| `unchanged`            | The file is identical to the draft's latest version.                                                                                                                                                                                |
| `webhook_inactive`     | The webhook is turned off. Turn it on before pinging or redelivering.                                                                                                                                                               |
| `other`                | Any other conflict. Read `error`.                                                                                                                                                                                                   |

### Who a tab acts as

A browser keeps one sign-in for all its tabs. Sign out in one tab and in as someone else, and
another tab still shows the first person: what it sends would be done as the second. So who a
client shows is pinned, as the rest of what it shows is:

- Every answer under `/api` to a signed-in request carries `Countersign-User`, the id of the
  person it was for, on refusals and errors too: a path with no route, a body that is not JSON or
  is too large, a rate limit and a 500 included. It is absent when nobody is signed in. The answer to a sign-in
  names the new person; the answer to a sign-out names nobody.
- A request may carry `Countersign-Acting-As`, the id of the person the client shows. If someone
  else is signed in, it is refused before anything else with 409 `signed_in_as_another`: nothing
  is read, written or recorded as done, not even that the session or token was used. The web
  app sends it with every request, reads included, so a retry from a tab of the wrong person is
  refused rather than replayed or answered with someone else's keys.
- If nobody is signed in, the header changes nothing: nothing can be done as anyone, and the
  request is answered as any signed-out request is (401 where a sign-in is needed). A tab whose
  session ended can sign in again and keep its page.
- The header is optional, but for one kind of answer. A script or the command line that leaves it
  out acts as whoever is signed in, as before. An API token that sends it is held to its owner the
  same way.
- An answer made for the person who asks needs it from a browser: every download (a copy stamped
  "downloaded by", a redline, the audit export, a sample file) and the evidence pack ("generated
  by"). A plain link carries the cookie but not the header, so from a tab still showing someone
  who signed out it would be made for whoever is signed in now. Without the header, a signed-in
  session gets 428 `acting_as_required` and nothing is done. Links to these addresses are never
  handed out: mail and webhooks link to pages of the app, which download through the API with the
  header. An API token needs no header (`curl -H "Authorization: Bearer …"` works as before).

### Acting on what you were shown

A write that acts on something you read names what you read, and is refused with 409 if it has
changed since, so nobody acts on a state they never saw:

| Write                                                     | Names                                                 | Refused with               |
| --------------------------------------------------------- | ----------------------------------------------------- | -------------------------- |
| Merge                                                     | `mainVersionId` and `draftVersionId` from the preview | `main_moved`, `head_moved` |
| Review                                                    | `versionId`, the version reviewed                     | `head_moved`               |
| Upload a version, save workbook or document edits         | `headVersionId`, the version the change was made on   | `head_moved`               |
| Open a placed copy into its draft                         | the draft's version when the copy was placed          | `head_moved`               |
| Reviewers of a change request, a file's default reviewers | `shownReviewers`, the list being replaced             | `changed_since_shown`      |
| Workspace settings                                        | `settingsRevision` from the workspace                 | `changed_since_shown`      |
| A webhook                                                 | `revision` from the webhook                           | `changed_since_shown`      |
| Replacing a webhook's secret                              | `revision` from the webhook                           | `changed_since_shown`      |

A refused write changes nothing. To make the change on what is there now, one read gives the
current value and what to name next time:

| After a refusal of           | Read                            | Name next time                                                  |
| ---------------------------- | ------------------------------- | --------------------------------------------------------------- |
| A change request's reviewers | `GET /change-requests/{id}`     | `askedReviewers` as `shownReviewers`                            |
| A file's default reviewers   | `GET /files/{id}`               | `defaultReviewers` as `shownReviewers`                          |
| Workspace settings           | `GET /workspaces/{id}`          | `workspace.settingsRevision`                                    |
| A webhook, or its secret     | `GET /workspaces/{id}/webhooks` | the webhook's `revision` (all of them, at most 20)              |
| A save, upload or review     | `GET /drafts/{id}`              | `head.id`; `head.authorId` says whose it is, `users` their name |

A change request's `reviewers` also lists people who reviewed without being asked and the rule's
approver, so send `askedReviewers`, not those.

The other writes name nothing, for these reasons:

- Closing or reopening a change request, and closing a draft: refused by status when it is already
  done (`request_not_open`, `draft_not_active`), or, to reopen, when another request is open on
  the draft (`already_exists`).
- Opening a change request: refused while another is open on the draft (`already_exists`).
- Changing a member's role, removing a member, deleting a webhook, adding or removing a key output,
  setting or clearing the column a sheet's rows are matched by (`PUT /files/{id}/row-keys`):
  each sets or removes one named thing, so the last one wins and nothing is merged away. Every
  comparison of the file's versions is made with its row keys from then on: two versions
  compared, a change request's diff and evidence, a merge (both sides), putting edits on a newer
  version, a copy sent back, a comment followed to a later version, "who changed this", tracing
  a cell, finding in a sheet and the key outputs. A summary made with keys is kept by them, so
  setting or clearing one never shows a count made another way as today's. The evidence says how
  the engine matched each sheet's rows (`whatChanged.rowMatching`), the key column it used
  (`whatChanged.rowsMatchedByKey`, with `named`: true when a person chose it, false when the
  comparison found it), and a chosen column that could not match the rows and why, as a
  notice and in that sheet's `whatChanged.rowMatching` entry (`keyNotUsed`: `column`, `header`,
  `why`: `repeats`, `empty`, `missing`, `unmatched`, `numbering` or `formulas` (a column that numbers the rows says
  where a row stands, not which record it is; one of formulas follows other cells, not the record)); the rows are then matched by what they hold, and nothing is refused. A merge keeps the
  key its comparison used. Setting or clearing a key dismisses the approvals of the file's open
  requests (`cr.approvals_dismissed`, saying why): they approved rows paired by the old one. An
  approval keeps the keys it was given under and counts for those alone, and a merge reads the
  keys once and is refused with 409 (`changed_since_shown`) if they change before it is written.
  A merged request is compared by the keys its merge went by, whatever the file's are later:
  its Changes view (`GET /change-requests/{id}/diff`, which gives the keys it compared by as
  `rowKeys`, and `rowKeysFixed`: true for a merged request, whose keys no picker changes), its
  evidence, and a trace or search that names it (`?cr=` on `/versions/{a}/trace/{b}` and
  `/versions/{a}/compare/{b}/find`).
  Writing a workbook's merge works out how its comparison matched rows, so no merge is recorded
  without it. A merge recorded before this was kept matched every sheet by content, and its
  evidence says so, from its first read on.
- Comments and replies add to what is there; resolving a thread twice is the same as once.
- Placing a copy only stores a candidate, which housekeeping removes if nothing uses it.

### Asking again

The writes that store a version or merge (saving edits, uploading a version, adding a file, opening
a placed copy into a draft, merging) accept an `Idempotency-Key` header: any 16 to 128 printable
characters without spaces, new for each change you mean to make (a UUID will do). If the answer is
lost (a timeout, a dropped connection), send the same request with the same key:

- after a success, you get that answer again, status and body, with `Idempotent-Replay: true`; the
  change was made once;
- while the first request is still running, 409 `in_progress`: ask again shortly;
- the same key with a different request (another route, body or file) is refused with 422
  `key_reused`.

To find out what happened without sending the write again, ask
`GET /api/idempotency/{key}` (the key encoded for a path, as `encodeURIComponent` does). It
answers for your own keys only:

- `{ "state": "done", "status": 200, "body": …, "canOpen": true }`: the change was made; `body`
  is its answer, as asking again would give it;
- `{ "state": "done", "status": 200, "body": null, "canOpen": false }`: the change was made, but
  you can no longer open the workspace it was made in (you were removed from it, or it was
  deleted), so its answer is not given. Do not send it again;
- `{ "state": "running" }`: the first request is still being worked on; ask again shortly;
- `{ "state": "none" }`: no write under this key is known. For a key first sent less than 24 hours
  ago, nothing has been written under it so far (it was refused or failed, cut short by a restart,
  or has not reached the server yet), so sending the write again with the same key is safe: it is
  made once. After 24 hours the server cannot tell: the kept answer is gone, and the key answers as
  one never sent does. Another person's key answers this too.

A client that lost an answer should ask here first, and send the write again only on `none`: a
large upload is then sent once more at most, and a save is never made twice.

Only a success is remembered: a refused or failed request asked again runs again, as things are
then. A success is kept in the same transaction as the change it made, so once a change has been
made, asking again with its key always gets its answer, even if the first answer never arrived or
something after the change failed. A request cut short when the server stopped made no change, so
its key is free again once the server is back. Keys are kept for 24 hours, apart for each person.
Without the header, a request behaves as it always did.

### Limits

The limits are per person or per address, so one script cannot slow everyone else down. "Person"
means the account, or the network address for a request with none; in the demo, whose visitors
share its sample people, the address and the sample person the visitor chose there, or the address
alone before they choose, with everyone at one address allowed twice one person's together
([configuration](configuration.md#limits-in-the-demo)). An IPv6 address counts by its /64. Each limit is a window that starts with its first request; a request counts as
one unless the table says otherwise.

Every limit is set well above the busiest use measured: the browser suite (`npm run e2e`), which
clicks through the whole app as several people far faster than anyone could, logged by the server
and counted for each key in its window. A limit the suite does not reach is measured from what the
page asks for.

| Limit                       | Routes                                                                                                                                      | Kept for                                | Allowance                 | Cost                                                         | Busiest measured             |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------- | ------------------------- | ------------------------------------------------------------ | ---------------------------- |
| Uploads                     | any route that takes a file                                                                                                                 | person                                  | 120 in 15 minutes         | 1                                                            | 33                           |
| Comparing two files         | `POST /api/compare` (stores nothing)                                                                                                        | person                                  | 60 in 15 minutes          | 1, taken before the body is read                             | 2                            |
| Versions saved              | workbook and document edits, uploads to a draft, rebases                                                                                    | person                                  | 60 a minute               | 1, refused saves included                                    | 23                           |
| Rebase previews             | `POST /api/drafts/{id}/rebase-preview`, `/rebase-conflict`                                                                                  | person                                  | 120 a minute              | 1                                                            | 1                            |
| Comments                    | `POST /api/change-requests/{id}/comments`, replies included                                                                                 | person                                  | 60 in 10 minutes          | 1 (1)                                                        | 2                            |
| Reviews                     | `POST /api/change-requests/{id}/reviews`                                                                                                    | person                                  | 60 in 10 minutes          | 1                                                            | 20                           |
| Workspaces created          | `POST /api/workspaces`                                                                                                                      | person                                  | 20 an hour                | 1                                                            | 1                            |
| Webhook pings, redeliveries | `POST /api/webhooks/{id}/ping`, `POST /api/webhook-deliveries/{id}/redeliver` (not in the demo)                                             | account                                 | 60 in 15 minutes          | 1                                                            | 2                            |
| Single conflicts            | `GET /api/change-requests/{id}/conflicts/{conflictId}`                                                                                      | person                                  | 120 a minute              | 1                                                            | one for each conflict opened |
| Evidence packs              | `GET /api/change-requests/{id}/evidence`                                                                                                    | person                                  | 60 a minute               | 1                                                            | 2                            |
| Evidence pack list pages    | `GET /api/change-requests/{id}/evidence/list`                                                                                               | person                                  | 300 a minute              | 1                                                            | one for each page turned     |
| Merged-file diffs           | `POST /api/change-requests/{id}/merged-diff`                                                                                                | person                                  | 60 a minute               | 1                                                            | 1                            |
| Parts of a sheet            | `GET /api/versions/{id}/sheet-window`, `GET /api/versions/{id}/cell-text`                                                                   | person                                  | 600 a minute              | 1                                                            | 65                           |
| Traces of a cell            | `GET /api/versions/{a}/trace/{b}`                                                                                                           | person                                  | 120 a minute              | 1                                                            | 25                           |
| Searches                    | `GET /api/versions/{a}/compare/{b}/find`                                                                                                    | person                                  | 240 a minute              | 1, and 1 for each million characters folded (3)              | at most 200 (2)              |
| Comparisons                 | `GET /api/versions/{a}/compare/{b}`, `GET /api/change-requests/{id}/diff`, `GET /api/files/{id}/since/{vid}`, `GET /api/versions/{id}/view` | person                                  | 120 a minute              | 1                                                            | 21                           |
| Files read again            | every route of the four rows above, from parts of a sheet on                                                                                | person                                  | 240 a minute              | 1 for each workbook read again, 2 for a task out of time (3) | 10                           |
| Changes of person           | `POST /api/demo/sign-in` (the demo only)                                                                                                    | address                                 | 120 a minute              | 1                                                            | 17                           |
| Failed sign-ins             | `POST /api/auth/sign-in`                                                                                                                    | address; account at an address; account | 30; 10; 100 in 15 minutes | 1 for each failure (a success takes its attempt back)        | 3                            |
| Setup                       | `POST /api/auth/setup`                                                                                                                      | address                                 | 10 in 15 minutes          | 1                                                            | 1                            |
| Password checks             | `POST /api/me/password`                                                                                                                     | account                                 | 10 in 15 minutes          | 1, forgotten after a success                                 | 2                            |
| Reset links asked for       | `POST /api/auth/password-reset`                                                                                                             | address                                 | 20 in 15 minutes          | 1                                                            | one for each link asked for  |
| Reset links used            | `POST /api/auth/password-reset/lookup`, `/complete`                                                                                         | address                                 | 20 in 15 minutes          | 1                                                            | 2                            |
| Invitation links used       | `POST /api/invitations/lookup`, `/accept`                                                                                                   | address                                 | 30 in 15 minutes          | 1                                                            | 3                            |
| Invitations sent            | `POST /api/workspaces/{id}/invitations`                                                                                                     | account                                 | 50 an hour                | 1                                                            | 2                            |

1. Two of the suite's flows post comments until the limit refuses one, to check the refusal and
   a long thread (61 and 50 in 10 minutes); someone writing them by hand posts a few.
2. The search box asks once typing pauses for 300 ms, so someone typing slowly asks once a key, at
   most about 200 a minute; a sheet the page holds whole is searched in the page, asking nothing.
3. Each workbook the engine had to read again for one of those reads (it no longer kept it, or
   another worker did) counts as one; the same read asked for again reads none, and opening new
   versions as fast as anyone clicks reads two for each. The first search of a sheet folds its text
   once for every search after it; folding is counted as searches (one for each million
   characters), never as files read again. The answer that read again is still given; past the
   minute's 240, the reads it covers are refused until it ends. A search matches letters in any case and
   with or without accents, as a browser's find does.

Two more limits share the engine rather than count requests:

- Engine work running at once: `COUNTERSIGN_TASKS_PER_PERSON` for each account, whoever invited
  it, answered `Retry-After: 2`. An answer already worked out (the same window or search asked again) takes none. The workers are
  shared fairly, between workspaces first and then between the people in each: no workspace and
  no person runs on all of them but one at most (one, with a single worker), and waiting work
  starts in turn, the workspace whose last piece started longest ago first. Work in no workspace
  counts as its person's own.
- Accounts and workspaces one person makes count as that person's. An account a member invited
  shares the turn of the person responsible for that member: the root of who invited whom, up to
  an account an administrator made or invited. A workspace a member created shares its creator's
  person's turn; one an administrator created takes turns of its own. That decides the order work
  starts in and each one's share of a full queue, never whether an everyday request is let in: a
  team one person invited is served together on a server with room, and making more accounts or
  workspaces gets no more of the engine when others are waiting. A member may create `COUNTERSIGN_WORKSPACES_PER_PERSON`
  workspaces in all (20 unless set); past that, `POST /api/workspaces` is refused with 403.
  Administrators are not limited.
- In the demo, whose visitors share its workspaces, each visitor takes turns as a workspace would,
  and everyone at one address together has at most twice `COUNTERSIGN_TASKS_PER_PERSON` running
  or waiting.
- When the queue of waiting work (`COUNTERSIGN_TASK_QUEUE`) is full and more than one workspace (or
  person responsible) has work in it, whoever holds their share of it or more is answered 429
  with `Retry-After: 10`, and others still get in, up to twice its size. Past that, a workspace or a
  person with nothing waiting still gets one piece in, up to four times its size.

Past any of them the answer is 429 with `Retry-After`; wait that many seconds and try again. When
the whole server is busy (the queue twice full, or four times full for someone with nothing
waiting), the answer is 503 with `Retry-After`. [Security](security.md#limits-on-attempts)
lists the limits on signing in.

### Reads say what cannot be done

A read never fails because an act would be refused. Some change requests are beyond what the engine
can do: their merge is over the merge budget, a file is over a limit lowered since it was stored, or
the work stopped (a worker stopped, or a task ran out of time). Reading such a request still answers
200: its page, its Changes view, its timeline, threads and evidence, and its list entry. Where
the work would have shown, the answer carries a `Refusal`, `{ kind, message }`:

| `kind`        | Means                                                                          |
| ------------- | ------------------------------------------------------------------------------ |
| `too_large`   | Over a limit; this holds until the files change. `message` says which limit.   |
| `timed_out`   | Ran out of time on a busy server. Asking again tries again, and may work.      |
| `unreadable`  | The engine refused one of the files as invalid.                                |
| `not_checked` | The work stopped, or a list has not compared it yet. Asking again tries again. |

| Read                                 | Where it is said                                                                                             |
| ------------------------------------ | ------------------------------------------------------------------------------------------------------------ |
| `GET /change-requests/{id}`          | `mergeRefusal` (also `blockers[0]`; merging is not possible) and `changesRefusal` (`summary` is its message) |
| `GET /change-requests/{id}/diff`     | `kind: "refused"`, with `fileKind` and `refusal` in place of the diff                                        |
| Lists, `GET /drafts/{id}`, versions  | `refusal` on the change summary (`counts` is null); `changesRefusal` on the draft                            |
| `GET /files/{id}`                    | `keyOutputsRefusal`, with `keyOutputs` empty                                                                 |
| `GET /change-requests/{id}/evidence` | `whatChanged.summary` and `whatChanged.notices`                                                              |

When the merge cannot be worked out but the draft can still be compared (a merge over its budget),
the page still shows the draft's changes, and the key-output impact falls back to the draft's own
changes. The acts answer the refusal itself: `POST .../merge-preview` and `POST .../merge` answer
413 `too_large` for a merge over its budget.

What a read found is remembered, so reading it again costs nothing:

- `too_large` and `unreadable` follow from the files and the size limits, and are remembered as
  a result is: they go when the files change (a new version) or the limits do (a restart with other
  settings). Asking again answers them from memory, since the answer cannot change.
- `timed_out` depends on the machine, not the files. It is remembered for reads, so a page or a
  list never pays for it again by itself. Asking again with `Cache-Control: no-cache` (what **Ask
  again** does) and every act (the merge preview, the merge) start the work again, one run at a
  time, and a success replaces it.
- `not_checked` may not happen again, and is remembered for a minute. Asking again and acts try
  again at once, as for `timed_out`.
- A list never waits for the engine. It shows what is stored or already known, and for a
  comparison nobody has made yet says `not_checked` with "Not compared yet. Open it to compare
  the changes." Opening the change request (or the version) compares it, and lists show it from
  then on. Open change requests are compared when the server starts.

## A worked example

This example ran against a fresh server on `localhost:4300`. The outputs shown are the ones it
returned, trimmed with `jq`. It uses a browser session only for what a token may not do: setting up
the server and making the workspace and the token.

```bash
API=http://localhost:4300/api
```

Set up the first administrator, which also signs them in, then make a workspace and a write token:

```bash
curl -s -c cookies -H 'content-type: application/json' \
  -d '{"name":"Ana Owner","email":"ana@example.com","password":"correct horse battery"}' \
  $API/auth/setup | jq -c '{id, role}'
```

```bash
curl -s -b cookies -H 'content-type: application/json' -d '{"name":"Deals"}' \
  $API/workspaces | jq -c '{id, name}'
```

```bash
TOKEN=$(curl -s -b cookies -H 'content-type: application/json' \
  -d '{"name":"Nightly report","scope":"write","expiresAt":null}' $API/me/tokens | jq -r .secret)
AUTH="Authorization: Bearer $TOKEN"
```

From here on, only the token is used. It cannot make a workspace:

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' -d '{"name":"Other"}' $API/workspaces | jq -c .
```

```json
{
  "code": "forbidden",
  "error": "An API token cannot do this. Sign in to the app in a browser to do it.",
  "requestId": "3c1094ed3ba0d147"
}
```

Upload a workbook. Its first version becomes Main:

```bash
curl -s -H "$AUTH" -F "file=@examples/Harbor Way Model - as sent.xlsx" \
  -F 'message=As sent to the lender' $API/workspaces/1/files | jq -c '{id, name, kind, mainVersionId}'
```

```json
{ "id": 1, "name": "Harbor Way Model - as sent.xlsx", "kind": "xlsx", "mainVersionId": 1 }
```

Start a draft, then change a cell. Each edit names the version it was made on (`headVersionId`):

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' -d '{"name":"Higher opex"}' \
  $API/files/1/drafts | jq -c '{id, headVersionId}'
```

```json
{ "id": 1, "headVersionId": 1 }
```

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' \
  -d '{"headVersionId":1,"edits":[{"kind":"set","sheet":"Assumptions","addr":"B20","input":"11.4"}]}' \
  $API/drafts/1/edits | jq -c '{id, number}'
```

```json
{ "id": 2, "number": 1 }
```

The same request sent again is refused, because the draft has moved on to version 2. This is the
`head_moved` answer shown under [errors](#errors), and it stops two scripts from overwriting each
other.

Edits made on a version that is no longer the newest can be put on the newest, as a three-way
merge: `POST /api/drafts/1/rebase-preview` with `editedOn` (the version they were made on),
`onto` (the newest), the `edits` (or `blocks` for a document) and any `resolutions`. The
version they were made on is the base, the newest is one side (option key `main`, "Use draft
version N’s") and the edits the other (`branch`, "Keep yours"), so rows and paragraphs pair as a merge
pairs them, never by address. It saves nothing, and answers as a merge preview does: a page of
conflicts from `conflictsFrom`, `conflictCount`, `decided`, `unresolved`, `clean`, and `gone`.
`POST /api/drafts/1/rebase` with the same body (and a `message`) writes the merged file, checks it
as a merge's file is checked, and saves it as the draft's next version. It is refused with 409
`head_moved` when `onto` is no longer the newest, `unresolved_conflicts` while a conflict is
undecided, and `self_check_failed` when the file fails its check; nothing is saved. A preview
stores nothing, and neither does a save refused for its decisions: they are checked, as the
preview checks them, before the edited file is written. A conflict the preview shows clipped is read whole with `POST
/api/drafts/1/rebase-conflict`: the same body as the preview, and its `conflictId` (404 when the
rebase has no such conflict).

Before a merge, the merged file can be seen as a diff: `POST /api/change-requests/1/merged-diff`
with the `resolutions` (undecided conflicts are Main's for now, and `unresolved` counts them),
`against` (`main`, the default: what the merge would change on Main; or `draft`: what Main
brings to the draft) and, for a workbook, `sheet`. It needs the right to merge and saves nothing.
A workbook comes one sheet at a time (the first with changes unless `sheet` names another;
`sheets` lists them all, and a name not among them is 404), in the shape of the Changes view
holding that one sheet; a document comes whole. `decided` says where each decision wrote in the merged file, and `undecided` where each conflict not decided yet is (showing Main's for now): cells on the sheet shown, or a paragraph's index. A single cell's conflict is placed by its address, so a decision that keeps Main's is listed too. A document's conflicts are all placed where the merge says each one's outcome sits, a decision keeping Main's included, and an undecided one where Main's stands in for it; one whose outcome is no paragraph (a header, footer or note) or leaves nothing is not. Any other conflict of a workbook is placed by one more merge, for at most 20 conflicts: a decision where it changes Main's for now, an undecided conflict where a decision other than Main's would write. Every conflict of the view in neither list, past the 20, a workbook's decision keeping Main's, or found nowhere, is named in `unplaced` (the first 1,000; `unplacedCount` gives how many), so a page can say how many it does not mark. `decisions` names the decisions the answer was worked out with, as the preview's does.

Open a change request, then read what it changes and what its checks found:

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' -d '{"title":"Opex to $11.40/SF"}' \
  $API/drafts/1/change-request | jq -c '{id, status}'
```

```json
{ "id": 1, "status": "open" }
```

```bash
curl -s -H "$AUTH" $API/change-requests/1/diff | jq -c '.diff.summary, (.diff.counts | {input, formula, recalc})'
```

```json
"47 cells changed on 3 sheets: 1 input, 46 recalculated"
{"input":1,"formula":0,"recalc":46}
```

```bash
curl -s -H "$AUTH" $API/change-requests/1 | jq -c '[.checks[] | {name, status}], .blockers'
```

```json
[{"name":"No new formula errors","status":"passed"},{"name":"No formulas replaced by typed numbers","status":"passed"},{"name":"Balance checks equal zero","status":"passed"},{"name":"Nothing is lost in writing","status":"passed"}]
["Needs 1 more approval from someone who did not write this change."]
```

Checks run in the background after a change request is opened or changed. A check still running
has the status `running`; one that could not run is `not-run`, which has not passed.

A merge names the versions of Main and the draft it was previewed on, so it never acts on a Main
or a draft nobody looked at. Take them from the preview:

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' -d '{"resolutions":{}}' \
  $API/change-requests/1/merge-preview | jq -c '{mainVersionId, draftVersionId}'
```

```json
{ "mainVersionId": 1, "draftVersionId": 2 }
```

Merging now is refused for the reason in `blockers`:

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' \
  -H "Idempotency-Key: $(uuidgen)" \
  -d '{"resolutions":{},"mainVersionId":1,"draftVersionId":2}' \
  $API/change-requests/1/merge | jq -c .
```

```json
{
  "code": "conflict",
  "error": "Needs 1 more approval from someone who did not write this change.",
  "reason": "merge_blocked",
  "blockers": ["Needs 1 more approval from someone who did not write this change."],
  "requestId": "38e034b85904f21c"
}
```

When Main has moved since the draft started, the merge writes a new file, and that file is read
back and checked before anything is stored. On a large workbook this takes a while. The change
request and `POST /api/change-requests/1/merge-preview` wait for it for 10 seconds from when they
were asked, then answer with what is known: `checkingMergedFile` is `true`, and `blockers` says
"Checking the merged file. Merging waits until this check is done." The work goes on in the
background, and asking again shares it rather than starting it over. Ask again until
`checkingMergedFile` is `false`. A merge request itself waits for the check, however long it
takes.

A preview says whether merging with its decisions would go through as things stand: `ready` is
`true` only when every conflict is decided, `blockers` is empty, and the merged file has been
checked for those decisions. It is never `true` while that check is unknown. The merged file
cannot be checked while a conflict is undecided, so such a preview has no blockers yet but is not
ready. `decisions` names the decisions the preview was worked out for: the same decisions, in any
order, give the same string, of the same length however many there are (`decisionsToken` in
`src/shared/api/change-requests.ts`). It names every decision sent, not only those of the page of
conflicts shown. A client that changes a decision should treat the preview it holds as out of date
until one arrives whose `decisions` names the new set.

A preview shows 50 conflicts at a time, from `conflictsFrom` (0 by default): send every decision
each time, and page through the conflicts with `conflictsFrom`. `conflictCount` is how many there
are, `decided` how many of them the decisions sent decide, and `unresolved` how many do not. A
long value in a conflict is clipped (`clipped: true`), a typed decision (`resolution`) included; fetch
the conflict whole with `GET /api/change-requests/1/conflicts/{conflictId}`. A decision a conflict
does not offer is refused with 400: `fields` names the first 50 such decisions and `fieldCount`
how many there are. Each person's preview is checked as their own: a newer preview from someone
else never stops yours. The merge's event on the timeline gives how
many conflicts were decided each way (`conflictsResolved`, `choices`) and a SHA-256 of the
decisions (`decisionsDigest`); the decisions themselves are in the evidence pack.

Once a reviewer approves the change request (`POST /api/change-requests/1/reviews` with the
version they reviewed), the same merge request succeeds. Had a version been added to the draft, or
Main moved, in between, it would be refused with `head_moved` or `main_moved`: preview again and
merge with the new ids. The workspace's lists are paged as
described above:

```bash
curl -s -H "$AUTH" "$API/workspaces/1/change-requests?limit=1" | jq -c '{n: (.items|length), nextCursor, users: (.users|keys)}'
```

```json
{ "n": 1, "nextCursor": null, "users": ["lyHhtQTA_iaQ"] }
```

## Webhooks

Instead of polling, a workspace owner can have events posted to a URL: a change request opened,
updated, closed, reopened or merged, a review, a comment, a check finished, and the rest listed in
the contract (`WebhookEvent` in [`src/shared/api/webhooks.ts`](../src/shared/api/webhooks.ts)). Owners set them up
in the workspace's settings in the app. Each delivery is signed. [Security](security.md#notifications-email-and-webhooks)
shows how to check a delivery's signature and refuse replays.

## The command line

The file commands (`countersign diff`, `merge`, `stamp`, `verify-evidence`) work on files without a
server, so a script that only compares or merges files needs no account or API. See
[the command line](cli.md).
