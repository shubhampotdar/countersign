# Security

How Countersign protects accounts and the files in it, and what it leaves to the people who run
it. To report a vulnerability, see [SECURITY.md](../SECURITY.md). How each part works is in
[architecture](architecture.md#identity); the settings are in [configuration](configuration.md).

## Accounts and passwords

- There is no open sign-up. Setup, which makes the first administrator, is open only while the
  instance has no administrator: from a fresh installation until setup or
  `countersign user create --admin` makes one. After that, accounts come from invitations or from
  an operator with `countersign user create`. `countersign user set-role` refuses to make the last
  administrator a member.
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
  using. `countersign user reset-password` ends them at once, before it prints the link, and
  `countersign user sign-out <email>` ends them without a reset.
- A reset link and an invitation link each work once, even when used twice at the same moment.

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
  workspace settings and review rules, webhooks and instance administration all need a signed-in
  browser. So a leaked token can neither entrench itself nor let anyone in. Each endpoint says
  which it is in the contract (`access: 'session'`), and a test holds every endpoint to this rule.
- The public routes that change something (setup, sign-in, accepting an invitation, using a reset
  link) refuse tokens too; only a browser session counts as signed in when an invitation is
  accepted.
- An `Authorization` header must be `Bearer` and a valid token. Anything else there is a 401, never
  ignored, so a proxy in front that uses HTTP Basic authentication must not pass its
  `Authorization` header on.
- A token can be given an expiry, shows when it was last used, and can be revoked at any time.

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
reset links (20) and invitation links (30) in 15 minutes, and invitations sent (50 an hour), have
limits of their own. Asking for reset links and using them are counted apart, so a flood of requests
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

In demo mode, setup, password sign-in, password changes and resets, invitations, API tokens and
session lists are turned off.

## What the operator must do

- Serve Countersign over HTTPS, set `COUNTERSIGN_BASE_URL` to its `https://` address (the address
  alone: serving it under a path is not supported), and set `COUNTERSIGN_TRUST_PROXY` when a proxy
  terminates TLS in front of it.
- Decide who can reach it. The server listens on 127.0.0.1 unless `COUNTERSIGN_HOST` says
  otherwise, so only the machine it runs on can; set `COUNTERSIGN_HOST=0.0.0.0` (or one address)
  only when it must be reached from elsewhere, such as from a container's published port.
- Back up the data folder; it holds the database, the stored files and the key that signs version
  stamps.
- Pass invitation and reset links only to the person they are for: until email arrives, the server
  hands them to the inviter or prints them.
