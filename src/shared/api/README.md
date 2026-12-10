# The API contract

Every request and response of the HTTP API is described here, as [zod](https://zod.dev) schemas. The server validates each request against them before a handler runs, and its tests validate each response. The web app takes its types from the same schemas, and the OpenAPI document at `/api/openapi.json` is generated from them. If a schema and the server disagree, the schema is right and the server has a bug.

This folder imports nothing but `zod` and the engine's browser types (`src/engine/browser.ts`), so the web app, the server and the command line can all use it.

## Finding a route's schemas

Each file holds one group of endpoints: `identity.ts`, `sessions.ts`, `invitations.ts`, `members.ts`, `tokens.ts`, `notifications.ts`, `instance.ts`, and the groups that predate them (`workspaces.ts`, `files.ts`, `drafts.ts`, `versions.ts`, `change-requests.ts`, `evidence.ts`). `index.ts` exports each group as a namespace, so `api.identity.signIn` is the sign-in endpoint. `links.ts` (`api.links`) is not endpoints: it holds the paths of the invitation and password reset pages and the functions that build those links, which the server uses to make them and the web app to route them.

Each endpoint is a constant made by `endpoint()` (in `endpoint.ts`), named for what it does in camelCase (`signIn`, `listMembers`, `getChangeRequest`). It holds everything about the route:

```ts
export const signIn = endpoint({
  method: 'POST',
  path: '/auth/sign-in',
  summary: 'Sign in with an email address and password',
  access: 'public',
  body: SignInBody,
  response: Me,
});
```

| Field             | What it is                                                                                                                                                                                                    |
| ----------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `method`, `path`  | The route, relative to `/api`. Path parameters are written `:name`, as in Express.                                                                                                                            |
| `summary`         | One line for the OpenAPI document.                                                                                                                                                                            |
| `access`          | Who may call it: `public` (anyone), `user` (a signed-in person, or an API token with the `read` scope for `GET` and `write` otherwise), or `session` (a signed-in person in the browser; tokens are refused). |
| `params`, `query` | Schemas for the path parameters and the query string. Both arrive as text, so their schemas turn text into numbers where needed.                                                                              |
| `body`            | The JSON body, or the text fields of a multipart upload.                                                                                                                                                      |
| `files`           | For uploads: the names of the multipart file fields.                                                                                                                                                          |
| `response`        | The JSON a successful call returns, or `'file'` for a download.                                                                                                                                               |

Schemas are named in PascalCase for what they describe: records (`Me`, `ApiToken`, `Member`), request bodies (`SignInBody`, `CreateTokenBody`) and responses that are not a record (`TokenCreated`). Each schema has a type of the same name, so `Me` is both the schema and `z.infer<typeof Me>`. To get the types of one endpoint, use the helpers in `endpoint.ts`: `RequestBody<typeof signIn>` (what a client sends) and `ResponseBody<typeof signIn>` (what it gets back).

## Conventions

**JSON names.** Every field of every request and response is camelCase (`draftId`, `createdAt`), whatever the database column behind it is called. A yes-or-no field is a boolean.

**Ids.** Records have positive integer ids. People have text ids (`priya` in the sample data; a random id for accounts made since). In a path, an id is written in decimal (`/files/12`). Ids say nothing about order or count: do not compute with them.

**Times.** Every time is a UTC instant in ISO 8601 with milliseconds, as `Date.toISOString()` writes it: `2026-12-10T09:30:00.000Z`. Fields that may be unset are `null`, never missing.

**Request bodies.** A body takes only the fields its schema declares: any other is a `400` whose `fields` names it (`{ "path": "dismissStale", "message": "is not a field of this request" }`). A field has the same name in a request as in the record it changes (`dismissStaleApprovals`). Every number, text and list in a request has a limit; `tests/server/request-limits.test.ts` fails on any that has none.

**API tokens.** An endpoint that changes who has access or what the rules are is `access: 'session'`, so a token cannot call it (D7); see `Access` in `endpoint.ts`.

**Secrets.** Passwords, invitation and reset tokens travel in request bodies, never in a URL, so they stay out of logs and browser history. An API token's secret is returned once, when the token is made, and cannot be read again.

**Errors.** Every failure, from every route, is JSON of one shape (`ErrorBody` in `common.ts`):

```json
{ "error": "Change request not found", "code": "not_found", "requestId": "7f3c9a1e2b4d6f80" }
```

- `error` is plain words a person can act on; show it as it is.
- `code` is for programs: `invalid_request` (400), `unauthenticated` (401), `forbidden` (403), `not_found` (404), `conflict` (409), `too_large` (413), `rate_limited` (429), `internal` (500) or `unavailable` (503). Branch on `code`, not on the wording.
- `requestId` is also in the `X-Request-Id` header and in the server's log line for the request; quote it when reporting a problem.
- `fields` lists what was wrong with each field when a request does not match its schema: `[{ "path": "reviewers.0", "message": "must be text" }]`.
- A refused merge adds `blockers` (rules not yet met), `conflicts` (conflicts still without a decision) or `residue` (what the merged file's self-check found).
- `429` and `503` carry a `Retry-After` header in seconds.

Someone who may not see a workspace gets `404` for everything in it, never `403`, so the answer does not reveal that it exists.

**Lists.** Endpoints added for 1.0 that return a list return a page (`page()` in `common.ts`):

```json
{ "items": [...], "nextCursor": "MTI" }
```

Ask for the next page with `?cursor=<nextCursor>`; `nextCursor` is `null` on the last page. `?limit=` sets the page size, from 1 to 200, default 50. A cursor is opaque: pass it back as it was given, and do not keep it between releases. Lists inside the older page responses (a workspace's files, a change request's timeline) are paginated in a later release.

**Success without a record** returns `{ "ok": true }` (`Ok`).

## Changing the contract

A schema that has been published is changed only in a way that old clients still read: add optional fields and new endpoints, never rename or remove. A change that breaks this is called out in the milestone report so the web track can follow it.
