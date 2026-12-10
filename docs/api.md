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
- A body refuses any field it does not declare, with a 400 that names the field. A misspelt field is
  never silently ignored.
- Ids are numbers, except people's ids, which are short strings. Times are ISO 8601 in UTC.
- Lists that grow with use are paged. They take `?limit=` (1 to 200, 50 by default) and `?cursor=`,
  and answer `{ items, nextCursor, users }`. Pass `nextCursor` back for the next page; it is `null`
  on the last page. `users` maps the id of every person the page mentions to their name, so you
  need no second request to show who did what.
- Every answer is `Cache-Control: no-store`.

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

| `code`            | Status | Meaning                                                                                   |
| ----------------- | ------ | ----------------------------------------------------------------------------------------- |
| `invalid_request` | 400    | The request is wrong; `fields` says what was wrong with each part.                        |
| `unauthenticated` | 401    | Not signed in, or the token is unknown, expired or revoked.                               |
| `forbidden`       | 403    | Signed in, but your role or your token's scope does not allow this.                       |
| `not_found`       | 404    | It does not exist, or it is in a workspace you are not in. The two look the same.         |
| `conflict`        | 409    | The state changed or a rule refused it; `reason` says which (see below).                  |
| `too_large`       | 413    | An upload or a file past a limit ([configuration](configuration.md)).                     |
| `rate_limited`    | 429    | Too many attempts. `Retry-After` says how many seconds to wait.                           |
| `internal`        | 500    | A fault in the server. The message is generic; the log has the details under `requestId`. |
| `unavailable`     | 503    | The server is busy or stopping. `Retry-After` says when to try again.                     |

A 409 always carries a `reason`:

| `reason`               | What to do                                                                                                                                                                     |
| ---------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `head_moved`           | The draft has a newer version. Read it, then make your change again on top of it.                                                                                              |
| `main_moved`           | Main changed since the merge was prepared. Preview the merge again.                                                                                                            |
| `request_not_open`     | The change request is closed or merged.                                                                                                                                        |
| `draft_not_active`     | The draft is merged or closed.                                                                                                                                                 |
| `copy_expired`         | The copy's token was used already or has expired. Upload the copy again.                                                                                                       |
| `merge_blocked`        | The rules refused the merge. `blockers` lists each reason.                                                                                                                     |
| `unresolved_conflicts` | Both sides changed the same thing. `conflicts` lists the decisions needed.                                                                                                     |
| `self_check_failed`    | The merged file failed its self-check. The message names the first three problems and what to do; `residue` has them all. The merge preview shows the same words as a blocker. |
| `already_exists`       | A name, account, membership, lock or open change request that exists already.                                                                                                  |
| `unchanged`            | The file is identical to the draft's latest version.                                                                                                                           |
| `webhook_inactive`     | The webhook is turned off. Turn it on before pinging or redelivering.                                                                                                          |
| `other`                | Any other conflict. Read `error`.                                                                                                                                              |

### Limits

The limits are per person or per address, so one script cannot slow everyone else down.

- Uploads: 120 in 15 minutes.
- Comparing two files without storing them: 60 in 15 minutes.
- Comments, replies included: 60 in 10 minutes.
- Engine work running at once: `COUNTERSIGN_TASKS_PER_PERSON`.

Past any of them the answer is 429 with `Retry-After`; wait that many seconds and try again. When
the whole server is busy, the answer is 503 with `Retry-After`. [Security](security.md#limits-on-attempts)
lists the limits on signing in.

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
has the status `running`; one that could not run is `not-run`, which has not passed. Merging now is refused for the reason in `blockers`:

```bash
curl -s -H "$AUTH" -H 'content-type: application/json' -d '{}' $API/change-requests/1/merge | jq -c .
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

Once a reviewer approves the change request (`POST /api/change-requests/1/reviews` with the
version they reviewed), the same merge request succeeds. The workspace's lists are paged as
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
