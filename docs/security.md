# Security

How Countersign protects accounts and the files in it, and what it leaves to the people who run
it. To report a vulnerability, see [SECURITY.md](../SECURITY.md). How each part works is in
[architecture](architecture.md#identity); the settings are in [configuration](configuration.md).

## Accounts and passwords

- There is no open sign-up. A fresh installation asks for its first administrator; after that,
  accounts come from invitations or from an operator with `countersign user create`.
- Passwords are at least 10 characters, with no rules about which characters. They are hashed with
  scrypt (N = 2^17, r = 8, p = 1) and a random salt; the parameters are stored with each hash, and
  a hash made with weaker ones is replaced at the next sign-in.
- Signing in with a wrong address and with a wrong password get the same answer, after the same
  work, so the answer does not say which addresses have accounts.
- Changing a password ends every other session of that person; setting one from a reset link ends
  all of them.

## Sessions

- A session is a random 256-bit token in a cookie that page scripts cannot read (`HttpOnly`) and
  other sites cannot send with their forms (`SameSite=Lax`). When `COUNTERSIGN_BASE_URL` starts with
  `https://`, the cookie is also `Secure` and takes the `__Host-` prefix, which ties it to the exact
  host.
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
  members, invitations, tokens, sessions, passwords and the account, workspace settings and review
  rules, webhooks and instance administration all need a signed-in browser. So a leaked token can
  neither entrench itself nor let anyone in. Each endpoint says which it is in the contract
  (`access: 'session'`), and a test holds every endpoint to this rule.
- A token can be given an expiry, shows when it was last used, and can be revoked at any time.

## Limits on requests

- Every request body refuses a field it does not declare, with a 400 naming it, so a misspelt field
  is never silently ignored.
- Every number, text and list a request may carry has a limit in the contract: rows up to 1,048,576
  and columns up to XFD (Excel's own), cell addresses of the form `B4`, ids of at most 15 digits,
  and lengths for every text and list. A test walks every endpoint's schemas and fails on any value
  without one. A request outside them is a 400, never work the server cannot finish.
- JSON bodies are at most 5 MB and are read only for routes that take one, after the caller is
  known; uploads are limited by `COUNTERSIGN_MAX_UPLOAD_MB`. A body the server cannot read (a
  broken %-escape in the address, a body that says it is gzip but is not, a multipart upload with
  no boundary or cut short) is a 400.

## Requests from other sites

Every request that changes something without an API token must come from the app's own pages,
which the browser states in `Sec-Fetch-Site` (or `Origin`); anything else is refused with 403. This
covers signing in too, so another site cannot sign a visitor into an account of its choosing. The API
sends no CORS headers, so other sites cannot read its answers either.

## Limits on attempts

Failed sign-ins are limited to 10 per account and 30 per network address in 15 minutes; setup,
password checks, reset and invitation links, and invitations sent have limits of their own. Over a
limit the answer is 429 with `Retry-After`. Ten wrong passwords therefore lock an account for up to
15 minutes, for its owner too: the price of making guessing slow. The counts are kept in memory and
start again when the server restarts.

Behind a reverse proxy, set `COUNTERSIGN_TRUST_PROXY` to the number of proxies so the limits count
the client's address rather than the proxy's. Leave it at `0` otherwise: a client could then name
any address it liked in `X-Forwarded-For`.

## Demo mode

`COUNTERSIGN_DEMO=true` turns off accounts: anyone who can reach the server can act as any person
without a password. It exists for the public demo and for local development, and must never be used
with real data. In demo mode, setup, password sign-in, invitations, API tokens and session lists are
turned off, and demo sign-in refuses any person who has a password.

## What the operator must do

- Serve Countersign over HTTPS, set `COUNTERSIGN_BASE_URL` to its `https://` address, and set
  `COUNTERSIGN_TRUST_PROXY` when a proxy terminates TLS in front of it.
- Back up the data folder; it holds the database, the stored files and the key that signs version
  stamps.
- Pass invitation and reset links only to the person they are for: until email arrives, the server
  hands them to the inviter or prints them.
