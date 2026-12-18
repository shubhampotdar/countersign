# Security

How Countersign protects accounts and the files in it, and what it leaves to the people who run
it. To report a vulnerability, see [SECURITY.md](../SECURITY.md). How each part works is in
[architecture](architecture.md#identity); the settings are in [configuration](configuration.md).

## In short

Countersign defends against:

- **Guessing and stealing sign-ins.** Passwords are hashed with scrypt, attempts are limited, and
  sessions, tokens and links are stored only as hashes ([accounts](#accounts-and-passwords),
  [sessions](#sessions), [limits on attempts](#limits-on-attempts)).
- **People doing more than their role allows.** Every route declares who may use it, and a test
  fails on one that does not. A workspace you are not in looks the same as one that does not exist
  ([who may do what](#who-may-do-what)).
- **A leaked API token.** It can never grant access or change the rules ([API tokens](#api-tokens)).
- **Other sites acting for a signed-in visitor.** Forged requests, framing, DNS rebinding and
  reading answers across sites are all refused ([requests from other sites](#requests-from-other-sites),
  [headers](#headers-host-names-and-caching)).
- **Hostile files and requests.** Size and shape limits apply to everything, and each file is read
  in a worker with capped memory and time ([limits on requests](#limits-on-requests)).
- **Floods.** Comments, mail and webhook deliveries each have a limit
  ([notifications](#notifications-email-and-webhooks)).
- **Quiet changes to the record.** Settings and access changes go to the audit log
  ([the audit log](#the-audit-log)), and evidence packs are signed.

It leaves to the operator, as [the last section](#what-the-operator-must-do) lists:

- the network and TLS in front of the server;
- the machine and its disk, including who can read the data folder and its backups (which hold the
  instance's keys);
- email delivery;
- keeping Node.js or the container image up to date.

It does not defend against:

- an administrator or workspace owner who misuses the access they were given;
- someone who can read the data folder;
- what a file does once it is downloaded and opened in Excel or Word. Countersign reads files but
  never runs their macros or links; Office may.

## Accounts and passwords

- There is no open sign-up. Setup, which makes the first administrator, is open only while the
  instance has no administrator: from a fresh installation until setup or
  `countersign user create --admin` makes one. After that, accounts come from invitations or from
  an operator with `countersign user create` or an administrator in the app. Neither
  `countersign user set-role` nor an administrator can make the last administrator a member.
- Passwords are at least 10 characters, with no rules about which characters. They are hashed with
  scrypt (N = 2^17, r = 8, p = 1) and a random salt; the parameters are stored with each hash, and
  a hash made with weaker ones is replaced at the next sign-in.
- Signing in with an address that has no account, as an account that has no password yet, and
  with a wrong password all get the same answer after the same work: one scrypt derivation, against
  a decoy hash when there is no password to check. A test counts the derivations. The limits below
  count the address as typed, so a 429 says nothing about it either.
- Changing your own password ends your other sessions and keeps your API tokens, which you made
  and can see and revoke on the same page.
- Setting a password from a reset link ends every session and every API token of that person, in
  the same transaction: whoever needed the link may be taking back an account someone else was
  using. `countersign user reset-password`, and an administrator making a reset link, end them at
  once, before the link exists; `countersign user sign-out <email>`, and an administrator's "end
  access", end them without a reset.
- A reset link and an invitation link each work once, even when used twice at the same moment.
- A browser tab cannot act as someone who signed out in another tab. Every answer names who it was
  for (`Countersign-User`), the web app sends who it shows with every change
  (`Countersign-Acting-As`), and a mismatch is refused before anything else is checked or written, the session's last use
  included (409 `signed_in_as_another`, [API](api.md#who-a-tab-acts-as)). A test sends a mismatch
  to every route, in a real instance and in the demo, and to every answer under /api that no route
  makes.
- A download or an evidence pack is made for the person who asks, so a browser must say who its
  tab shows to get one (428 `acting_as_required` without it): a plain link from an old tab cannot
  make a copy stamped with the name of whoever is signed in now. The routes it covers are found by
  a test from what each GET answers (a file, a download, the caller named, a row about the caller
  written), so a new download route is held to it on the day it is added.

## Sessions

- A session is a random 256-bit token in a cookie that page scripts cannot read (`HttpOnly`) and
  other sites cannot send with their forms (`SameSite=Lax`). When `COUNTERSIGN_BASE_URL` is an
  `https://` address, the cookie is also `Secure` and takes the `__Host-` prefix, which ties it to
  the exact host.
- The database stores the SHA-256 of each token, never the token, so a copy of the database cannot
  be used to sign in. The same holds for API tokens, invitation links and reset links.
- A session ends after `COUNTERSIGN_SESSION_IDLE_DAYS` (14) without use, or
  `COUNTERSIGN_SESSION_MAX_DAYS` (30) after sign-in, whichever is first. Each person can see their
  sessions, with the browser and address each was last used from, and end any of them.

## API tokens

- A token is shown once, when it is made, and stored as a hash. It acts as the person who made it,
  never with more access, and only for reading (`read`) or for everything they may do (`write`).
- A token works within the workflow (files, drafts, change requests, reviews, merges, checks) as far
  as its owner's role and its scope allow. It cannot change who has access or what the rules are:
  members, invitations, tokens, sessions, passwords and the account, creating a workspace,
  workspace settings and review rules, adding and removing key outputs (which decide the approvals
  the impact rule asks for), webhooks and instance administration all need a signed-in browser.
  Locking and tagging a version stay open to a write token. So a leaked token can neither entrench itself nor let anyone in. Each endpoint says
  which it is in the contract (`access: 'session'`), and a test holds every endpoint to this rule.
- The public routes that change something (setup, sign-in, accepting an invitation, using a reset
  link) refuse tokens too; only a browser session counts as signed in when an invitation is
  accepted.
- An `Authorization` header must be `Bearer` and a valid token. Anything else there is a 401, never
  ignored, so a proxy in front that uses HTTP Basic authentication must not pass its
  `Authorization` header on.
- A token can be given an expiry, shows when it was last used, and can be revoked at any time.

## Who may do what

- An instance has administrators and members. Administrators manage people, the instance's settings
  and the audit log. Being one does not let them into a workspace: they must make themselves an
  owner of it, which is recorded in the audit log.
- In a workspace, people are owners, editors, reviewers or viewers. Everyone in it can read its
  files, versions, diffs, change requests and evidence packs. Reviewers and up comment and review.
  Editors and up upload files, start drafts, and open, close and reopen their own change requests.
  Editors and owners merge, or owners alone when the workspace says so. Only owners act on other
  people's drafts and change requests, lock and tag versions, choose key outputs, and manage
  settings, rules, members and invitations. A workspace always keeps one owner.
- Someone who is not a member gets the same 404, word for word, as for something that does not
  exist, so nobody can find out which workspaces, files or change requests there are. A member
  whose role does not allow something gets 403 and the reason. The home page lists only your
  workspaces, and only the people you share one with.
- Anyone signed in can create a workspace, and owns it, unless an administrator has set the
  instance so only administrators can.
- All of this is one table and one function,
  [`src/server/auth/policy.ts`](../src/server/auth/policy.ts). Every route declares the action it
  performs and the thing its path names; the check runs before the request's body is read. A test
  walks every route and fails on one without a permission, or one that looks up the wrong kind of
  thing. Another calls every route in a workspace as each role, an outsider and an administrator.
- An API token has its owner's role, no more. Reviewers named on a change request, and a
  workspace's impact approver, must be members who can review. Nobody can approve their own change
  request.
- One function decides who may add a version to a draft, and every way a version arrives calls it
  inside the transaction that writes it: an upload, either in-browser editor, and a returned copy.
  An editor adds to their own drafts only; someone else's gets the same 403 as any other change to
  it. A test walks every route that can change a draft or change request as an editor who is not
  its author.
- An approval counts for what was approved, worked out from the versions each time it is asked,
  in one function ([`approvals.ts`](../src/server/workflow/approvals.ts)) that the merge preview,
  the merge and every count use. An approval names a version. It counts for the draft's newest
  version only if it names that version, or if every version since was added by the change
  request's author and the workspace's "dismiss stale approvals" setting is off. Closing the
  request, adding versions while it is closed and reopening it change nothing; a version added
  while it is closed is on its timeline too. A test generates sequences of approvals, versions by
  the author and by an owner, closing, reopening and merging, and holds Main to receiving only
  versions a counted approval covers.
- Nobody's approval counts for content they wrote: the person who opened the change request and
  everyone who added a version to its draft. Their review is recorded and shown, with why it does
  not count (`counts` and `notCountedReason`).
- A required check counts only reports from the account the workspace names for it, when it names
  one (an owner or editor, best an account made for the outside system, with a token). When it
  names none, any member who may contribute can report it. A report by someone who wrote part of the
  change, the named account included, is recorded and shown as not counting, as their approval would
  be. A reported
  check cannot take a built-in check's name, however it is spelt.

The table, written from the policy itself:

<!-- policy-table:start (written by npm run docs:tables) -->

| Action       | What it covers                                                                                                                                        | Owner | Editor | Reviewer | Viewer |
| ------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------- | :---: | :----: | :------: | :----: |
| `read`       | See files, versions, diffs, drafts, change requests, comments and evidence packs                                                                      |  yes  |  yes   |   yes    |  yes   |
| `comment`    | Comment and reply on change requests                                                                                                                  |  yes  |  yes   |   yes    |        |
| `review`     | Approve or request changes; be asked to review                                                                                                        |  yes  |  yes   |   yes    |        |
| `contribute` | Upload files; start drafts and add versions, open, close and reopen change requests (their own; owners anyone’s); report checks on any change request |  yes  |  yes   |          |        |
| `merge`      | Merge a change request that meets the rules (owners only when the workspace says so)                                                                  |  yes  |  yes   |          |        |
| `manage`     | Lock and tag versions, choose key outputs and default reviewers                                                                                       |  yes  |        |          |        |
| `administer` | Change settings and rules, members, invitations and webhooks                                                                                          |  yes  |        |          |        |

<!-- policy-table:end -->

## The audit log

- The audit log records security-relevant actions, apart from the activity people see on a file:
  - setup, sign-in and failed sign-in (with the address tried);
  - accounts made, instance roles, passwords changed and reset, reset links, and access ended;
  - API tokens made and revoked;
  - invitations made, withdrawn and accepted;
  - workspaces created, their settings and rules, member roles and removals, and an administrator
    making themselves an owner;
  - merges, and merges refused after someone asked for one, including by the access check
    (`merge-refused`, with the reason code, the kinds of what stopped it as codes, and how many),
    locked versions, instance settings, and each export of the log itself;
  - a change request an upgrade closed because another was open on the same draft
    (`request-closed-by-upgrade`), also said on that request's timeline.
- It never carries words or figures from a file: administrators who read it may not be members of
  the workspace. A refused merge's reasons in full are on the change request's timeline, which only
  members see.
- Each event says who, what, the target (named as it was then), when, the client's address and the
  request's id, which is also in the server log. The command line on the server is recorded with no
  person and no address.
- It is append-only: the database refuses to change or delete an event, and its ids are never
  given twice.
- Administrators can read it, filter it by action, person, workspace and time, and export it as
  CSV. Text that a spreadsheet would run as a formula is prefixed with an apostrophe.

## Limits on requests

- Every request body refuses a field it does not declare, with a 400 naming it, so a misspelt field
  is never silently ignored. A refusal is in the server's own words, never the schema library's.
- Every number, text and list a request may carry has a limit in the contract: rows up to 1,048,576
  and columns up to XFD (Excel's own), cell addresses of the form `B4`, ids of at most 15 digits,
  and lengths for every text and list. A test walks every endpoint's schemas and fails on any value
  without one, or on a field named like a row or a column that is not typed as one. A request
  outside them is a 400, never work the server cannot finish.
- JSON bodies are at most 5 MB and are read only for routes that take one, after the caller is
  known; uploads are limited by `COUNTERSIGN_MAX_UPLOAD_MB`. A body the server cannot read (a
  broken %-escape in the address, a body that says it is gzip but is not, a multipart upload with
  no boundary or cut short) is a 400.
- An upload is streamed to the staging folder, never held in memory, and read by an engine worker
  whose heap is capped: a file built to exhaust memory or time stops that worker alone and is
  refused with `413` (see [configuration](configuration.md#memory)). Before any of it is read,
  uploads are limited to 120 per 15 minutes per account (or address, without one), and comparing
  two files, which needs no workspace, to 60 per 15 minutes per address.

## Headers, host names and caching

- Every response carries a Content-Security-Policy that allows the app's own scripts, styles,
  fonts and connections only: no inline script, no other origin, no plugins, and no framing
  (`frame-ancestors 'none'`, and `X-Frame-Options: DENY` for older browsers), with
  `X-Content-Type-Options: nosniff` and no referrer. When `COUNTERSIGN_BASE_URL` is an `https://`
  address, `Strict-Transport-Security` tells browsers to use HTTPS for a year.
- A request must name a host the instance answers to, or it is refused with `421`: with
  `COUNTERSIGN_BASE_URL`, its host and port; without one, on a loopback address, only
  `localhost`, `127.0.0.1` and `[::1]`. This stops a page on another site from reaching a server
  on the visitor's machine by pointing its own name at `127.0.0.1` (DNS rebinding). Behind a proxy,
  the host comes from `X-Forwarded-Host` when `COUNTERSIGN_TRUST_PROXY` trusts the proxy, so the
  proxy must pass the host it was asked for on. `/healthz` and `/readyz` are exempt, since
  probes come by address.
- Every API answer, downloads included, is `Cache-Control: no-store`: neither the browser nor a
  proxy keeps a copy of private data.
- JSON answers of 16 KB or more are gzip-compressed for a client that accepts it; smaller ones
  never are. An answer that holds a secret (a new API token, a session's details) is small, so it
  is never compressed beside text a visitor chose, which is what a compression attack (BREACH)
  needs.
- An error never carries a stack trace or a path: an unexpected one is answered with a generic
  message and the request id.

## Requests from other sites

Every request that changes something and was not authenticated by an API token must come from the
app's own pages. The browser says so in `Sec-Fetch-Site` (`same-origin`, or `none` for a request
the person started themself), or, in browsers too old
to send that, in `Origin`, which must be the origin of `COUNTERSIGN_BASE_URL` (or the request's own
when that is unset). Anything else is refused with 403. A request with neither header is not from
a browser, which no other site can make on a visitor's behalf, and is let through. The check covers
signing in too, so another site cannot sign a visitor into an account of its choosing. The exemption
follows how the request was authenticated, not what its headers say: the check runs after
authentication, and a malformed `Authorization` header is a 401, so a header cannot buy it. The API
sends no CORS headers, so other sites cannot read its answers either.

## Limits on attempts

Sign-in counts failures only (a success takes its attempt back), in windows of 15 minutes:

- 10 per account from one network address. Over it, that address cannot try that account until the
  window ends; the owner, from anywhere else, still can.
- 100 per account from all addresses together, a ceiling only ten or more addresses can reach.
- 30 per network address, whatever accounts it tries.

An IPv6 address counts by its /64, the block one subscriber is usually given; an IPv4 address on its
own. Setup (10), password checks when you change yours (10), asking for a reset link (20), using
reset links (20) and invitation links (30) in 15 minutes, invitations sent (50 an hour), workspaces created (20
an hour per person), comments, replies included (60 in 10 minutes per person, since each one notifies
people and may call webhooks), and reviews (60 in 10 minutes per person, for the same reason), have limits of their own. Asking for reset links and using them are counted apart, so a flood of requests
for links cannot stop a link from being used. Over a limit the answer is 429 with `Retry-After`.

What an attacker can still do:

- With ten or more addresses, guess 100 passwords per account every 15 minutes, 9,600 a day. A
  password of 10 characters that is not a common one outlasts that.
- By spending those 100 guesses, lock an account for everyone, its owner included, for up to 15
  minutes at a time: the price of having a ceiling at all. From fewer than ten addresses (or /64s)
  they cannot lock anyone out.
- With many addresses, spread guesses over many accounts, 30 per address in each window.
- Each limit holds at most 10,000 keys (about 2 MB). When one is full it forgets windows that have
  ended first, then the thousand oldest. An attacker with hundreds of addresses (one IPv6 /48 holds
  65,536 /64s) who makes more than 10,000 keys in 15 minutes can push their own earlier counts out,
  and so get past the ceiling of 100. At that scale the defence is the password itself and a limit in
  front of Countersign, at the reverse proxy or the firewall.
- Restart the count, if they can restart the server: the counts are kept in memory.

Behind a reverse proxy, set `COUNTERSIGN_TRUST_PROXY` to the number of proxies so the limits count
the client's address rather than the proxy's. Leave it at `0` otherwise: a client could then name
any address it liked in `X-Forwarded-For`, and a test holds the server to ignoring it.

## Notifications, email and webhooks

- A notification is shown only while its person is a member of its workspace: once they leave, the
  ones from it are never listed, counted, marked or emailed, and nothing new from it reaches them.
  Nobody is notified about something they did themselves.
- Email goes over TLS: `smtps://`, or `smtp://` with STARTTLS required, except to a mail server on
  the same machine (`localhost`, `127.0.0.1`, `::1`), such as a mail catcher in development.
- A webhook is an owner's to make, change and delete, from a signed-in browser only; each change is
  in the audit log. Its secret starts with `whsec_`, is shown once (when it is made or replaced),
  and is kept encrypted with a key the instance makes for itself; the audit log never holds it.
  Each delivery carries `X-Countersign-Timestamp` (when it was sent, in Unix seconds) and
  `X-Countersign-Signature: sha256=<hex HMAC-SHA256 of "<timestamp>.<body>" with the secret>`, so a
  receiver can tell it came from this instance and was not replayed later. A receiver should:
  1. compute the HMAC over the timestamp header, a full stop and the raw body bytes (before any
     JSON parsing), and compare it with the header in constant time;
  2. refuse a timestamp more than about 5 minutes from its own clock;
  3. drop a delivery whose `X-Countersign-Delivery` id it has already handled. Delivery is at least
     once: a delivery in flight when the server stops is sent again, and so is one whose answer was
     lost. A redelivery asked for by an owner has a new id.

  ```js
  const timestamp = req.headers['x-countersign-timestamp'];
  const expected =
    'sha256=' + createHmac('sha256', secret).update(`${timestamp}.${rawBody}`).digest('hex');
  const given = String(req.headers['x-countersign-signature']);
  const fresh = Math.abs(Date.now() / 1000 - Number(timestamp)) <= 300;
  const valid =
    given.length === expected.length && timingSafeEqual(Buffer.from(given), Buffer.from(expected));
  if (!valid || !fresh || seen.has(req.headers['x-countersign-delivery'])) return refuse();
  ```

- A webhook may reach only a global unicast address: none in IANA's special-purpose registries for
  IPv4 and IPv6 (private, loopback, link-local, the cloud metadata address, documentation,
  benchmarking, multicast and the rest), and for IPv6 only one in `2000::/3`. The ranges are one
  table, `SPECIAL_PURPOSE` in [`address.ts`](../src/server/webhooks/address.ts), with a test for
  each. Nor may it use a URL with a user name or password. An IPv6 address that holds an IPv4 address in the mapped form (`::ffff:a.b.c.d`) or NAT64
  (`64:ff9b::/96`) is judged as that IPv4 address; the IPv4-compatible (`::a.b.c.d`) and
  IPv4-translated (`::ffff:0:a.b.c.d`) forms lie outside `2000::/3` and are refused, whatever they
  hold; the tunnel and
  translation ranges that can reach any IPv4 address through a gateway (Teredo `2001::/32`, 6to4
  `2002::/16`, local-use NAT64 `64:ff9b:1::/48`) are refused outright. The address is checked when
  it is saved, and again before every delivery, and the connection is made to the address that was
  checked, so a name that later resolves elsewhere cannot redirect it. Redirects are not followed.
  `COUNTERSIGN_WEBHOOKS_ALLOW_PRIVATE=true` allows private addresses, for a receiver on the same
  network.
- One slow or unanswering receiver cannot hold up anyone else's: each try has one 10-second limit
  over the whole exchange (lookup, connection, the answer's head and body), reading the answer
  stops once 1 KB of it has come and the connection is closed, and four deliveries are sent at
  once. The people who made the webhooks take turns, with at most one delivery in flight for each
  person's webhooks, so one owner's many slow receivers hold up nobody else. A webhook whose
  receiver did not answer in time waits before its next try, 1 minute and doubling to an hour,
  so it stops taking turns. A workspace has at most 20 webhooks.
- A webhook that is off sends nothing. Turning it off closes its waiting deliveries as not sent,
  and a ping or redelivery to it is refused (409, `webhook_inactive`).
- A delivery that fails is tried again after 1, 5, 30, 120 and 360 minutes, then marked failed. A
  webhook is turned off by the server when 20 tries in a row have failed and the first of them was
  more than 24 hours ago: its waiting deliveries are marked failed, the audit log records
  `webhook-disabled`, and the webhook shows `disabledAt` and `disabledReason` until an owner turns
  it on again.
- The queue and the log are bounded. At most 100 deliveries of one webhook wait to be sent: a ping
  or redelivery beyond that is refused (429, `rate_limited`), and a new event makes room by marking
  the oldest waiting delivery failed, so the workflow is never refused. The webhook counts the
  events dropped this way and when the first was (`droppedCount`, `droppedSince`) until a delivery
  succeeds with nothing left waiting, and the audit log records `webhook-deliveries-dropped` once
  for each such run. One person may ask for 60
  pings and redeliveries in 15 minutes (429, `rate_limited`, with `Retry-After`). A webhook's log
  keeps its newest 1,000 deliveries, for at most 30 days.
- Email to one address is limited to 20 notifications an hour; the 20th says more are waiting, and
  the app keeps every notification. A flood of comments or mentions is not a flood of email.
- Default reviewers must be members who may review; they leave the list when they leave the
  workspace or become viewers, are asked only if they still may review when a change request
  opens, and naming someone outside the workspace gets the same answer whether or not the account
  exists.
- Webhooks do not run in demo mode.
- Pages and lists name only the people they refer to who are, or once acted, in their workspace,
  and each later page of a list names the people on it. `GET /people` lists only people who share a
  workspace with the person asking; with `workspace`, only that workspace's current members (404
  to anyone outside it), and with `can=review` too, only those who may review.

## What a mark does not protect against

The marks on a workbook (cells "not recalculated") and its version stamp guard against accident:
a value nobody recalculated being taken for one that was, or a returned copy losing track of the
version it came from. They do not hold against someone who edits the file's XML by hand. Remove
the request to recalculate on opening, or the stamp, and the marks go: such a file cannot be told
from one Excel recalculated and saved, and whoever edits the package could as easily type the
number itself. The defence against that is the rest of the workflow: a reviewer reads the change,
an approval counts only for the bytes that were reviewed, and the audit log records who did what.

## Demo mode

`COUNTERSIGN_DEMO=true` turns off accounts: anyone who can reach the server can act as any sample
person without a password. It exists for the public demo and for local development, and cannot be
turned on for real data:

- A database is the demo's or a real instance's for life. The demo's seed marks its database as it
  makes it; demo mode refuses to start on any database without the mark (or with anyone in it who
  has a password), and never creates one. A start outside demo mode refuses a marked database. Each
  refusal is one line saying what to do instead.
- Demo sign-in becomes only the sample people the seed made. Nobody is taken for a sample person
  because they have no password, so an administrator made by `countersign user create --admin`, who
  has none until their link is used, is never one.
- A start outside demo mode ends every session and API token of anyone without a password, in case
  one was left from demo mode.
- The demo's stamp key is public (its sample files are committed). Only a marked database is ever
  given it; a real instance makes its own at random, so a stamp made with the demo's key never
  verifies there.
- The first line demo mode logs is a warning that it serves the sample data without sign-in.
  `npm run demo` and `npm run dev` turn it on, each on a data folder the demo's seed made, and so
  does the hosted demo's entry point; `npm start` and `countersign serve` never do.

In demo mode, setup, password sign-in, password changes and resets, invitations, changes to
members, API tokens, session lists and instance administration are turned off. The sample people
have roles, so the demo shows what each may do.

## What the operator must do

- Serve Countersign over HTTPS, set `COUNTERSIGN_BASE_URL` to its `https://` address (the address
  alone: serving it under a path is not supported), and set `COUNTERSIGN_TRUST_PROXY` when a proxy
  terminates TLS in front of it.
- Decide who can reach it. The server listens on 127.0.0.1 unless `COUNTERSIGN_HOST` says
  otherwise, so only the machine it runs on can; set `COUNTERSIGN_HOST=0.0.0.0` (or one address)
  only when it must be reached from elsewhere, such as from a container's published port.
- Back up the data folder with `countersign backup <folder>`, which is safe while the server runs
  ([self-hosting](self-hosting.md#backups)). The database holds the instance's keys: the ones that
  sign version stamps and evidence packs, and the one that seals webhook secrets. Anyone with a copy of the folder or a backup has those keys, so keep both where only the
  operator can read them.
- Set up email (`COUNTERSIGN_SMTP_URL`, `COUNTERSIGN_EMAIL_FROM`) so invitation and reset links go
  only to the person they are for. Without email, the person who invites is shown the invitation
  link and must pass it on, and reset links come only from an administrator or from
  `countersign user reset-password`. Keep `.env` readable only by the operator: the SMTP address
  can hold the mail server's password.
- Keep Node.js 22, or the container image, up to date. Countersign's dependencies are pinned in
  `package-lock.json`; a new release updates them.
