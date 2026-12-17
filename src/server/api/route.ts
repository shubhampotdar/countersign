/**
 * Routes as data. Each route pairs an endpoint of the contract
 * (src/shared/api) with the function that handles it; `mountRoutes` turns
 * the list into Express routes that check every request against the
 * endpoint's schemas before the handler sees it. Each route also
 * declares what it needs (D8, access.ts). Who is asking is settled first, then
 * the endpoint's access and the route's permission are checked, before the
 * query or the body is read (an upload included). A handler receives its
 * parameters, query and body already parsed and typed, and returns what the
 * endpoint's response schema describes, or a `FileReply` for a download.
 */
import { currentRequest } from '../work/request-context';
import { randomBytes } from 'node:crypto';
import express, {
  type NextFunction,
  type Request,
  type RequestHandler,
  type Response,
  type Router,
} from 'express';
import multer, { MulterError } from 'multer';
import type { BlobStore } from '../blobs/blob-store';
import type { z } from 'zod';
import { ACTING_AS_HEADER, type Ok, USER_HEADER } from '../../shared/api/common';
import {
  type Body,
  type EndpointSpec,
  forTheCaller,
  type Params,
  type Query,
} from '../../shared/api/endpoint';
import { fieldIssues, issueCount, issueSummary } from '../../shared/api/issues';
import { audit, type AuditEntry } from '../auth/audit';
import type { Client } from '../auth/core';
import { checkSameOrigin } from '../auth/cross-site';
import { admit, type Auth, type Gate } from '../auth/gate';
import { type Actor, decide } from '../auth/policy';
import type { Db } from '../db';
import { HttpError } from '../errors';
import { sendJson } from '../http/compress';
import { safeFileName } from '../text';
import { actorOf, findAll, type Found, type Permission, resourceOf } from './access';
import { discardUploads, stagingStorage, type UploadedFile, uploadsOf } from './uploads';
import { claimKey, keepAnswer, type KeyClaim, keyOf, requestHash } from './idempotency';

export type { UploadedFile } from './uploads';

/** The text fields a multipart upload may carry besides its files. */
const MAX_UPLOAD_FIELDS = 10;
/** JSON bodies are small (comments, cell edits); files arrive as multipart uploads. */
const JSON_BODY_LIMIT = '5mb';
const readJson = express.json({ limit: JSON_BODY_LIMIT });

/** A download: bytes, the name to save them under and their media type. */
export class FileReply {
  constructor(
    readonly bytes: Buffer,
    readonly name: string,
    readonly type: string,
  ) {}
}

/** The names of an endpoint's file fields. */
type FileField<E extends EndpointSpec> = E['files'] extends readonly (infer F extends string)[]
  ? F
  : never;

/** What a handler is given. */
export interface RouteContext<E extends EndpointSpec> {
  params: Params<E>;
  query: Query<E>;
  body: Body<E>;
  /** the uploaded files, by field name; every field is there, or the request was refused */
  files: Record<FileField<E>, UploadedFile>;
  /** who is making the request; null only on a public route */
  auth: Auth | null;
  /** the id of the person making the request; 401 on a public route when nobody is signed in */
  actor(): string;
  /** the person making the request, as the policy sees them; 401 as `actor()` */
  who(): Actor;
  /** what the route's path points at, each with its workspace, as its permission found them */
  found: Found[];
  /** record a security-relevant event (D16) as done by this request's person, from its address */
  audit(entry: AuditEntry): void;
  /** the caller's network address and browser */
  client: Client;
  /** where the app is opened, for links: COUNTERSIGN_BASE_URL or this request's origin */
  origin: string;
  /** start a session for `userId` and give this browser its cookie */
  signIn(userId: string): void;
  /** end this request's session, if it has one, and drop the cookie */
  signOut(): void;
  /** offer a JSON reply as a download under `name` */
  attachment(name: string): void;
  /**
   * For a write: how its answer, and its success on the audit log, are made
   * from what it wrote. Done in the transaction that writes, when the workflow
   * calls `settle` (request-context.ts), so they commit with the write, and
   * so does the answer kept for an Idempotency-Key. Call before the write.
   */
  onCommit<T>(answer: (written: T) => unknown): void;
  /** The answer made in the write's transaction (`onCommit`), to return. */
  committed(): RawJson;
}

/**
 * JSON made elsewhere (by an engine worker), sent on as it is: the request
 * thread neither parses nor serialises a model or a diff (D12).
 */
export class RawJson {
  constructor(readonly bytes: Uint8Array) {}
}

/** A reply, or a reply whose fields may be JSON made elsewhere. */
type WithRaw<T> = T | RawJson | (T extends object ? { [K in keyof T]: T[K] | RawJson } : never);

type Result<E extends EndpointSpec> = E['response'] extends z.ZodType
  ? WithRaw<z.output<E['response']>>
  : FileReply;

/**
 * How a route that changes anything (any method but GET) makes its change one
 * write, so a write without its audit entry cannot exist (docs/architecture.md):
 * - `in-transaction`: the route layer runs the handler in one transaction that
 *   takes the write lock; the handler must not wait on anything (the default);
 * - `settles`: the handler waits on work first (the engine, a password hash), then
 *   writes everything, its audit entry and its answer (`onCommit`) in one
 *   transaction that calls `settle` (work/request-context.ts);
 * - `nothing`: it works something out and stores nothing.
 */
export type Writes = 'in-transaction' | 'settles' | 'nothing';

export interface Route {
  readonly endpoint: EndpointSpec;
  /** for any method but GET: how its change is made one write */
  readonly writes?: Writes;
  /** what the route needs, checked before the handler runs (D8) */
  readonly permission: Permission;
  /** declared as a method so a route of any endpoint fits in one list */
  handle(context: RouteContext<EndpointSpec>): unknown;
  /** told when the permission refuses someone signed in (403), to put it on the record */
  readonly refused?: (refusal: Refusal, error: HttpError) => void;
}

/** A request the route's permission refused: what it named, and the audit as the person asking. */
export interface Refusal {
  params: unknown;
  audit(entry: AuditEntry): void;
}

/**
 * Pair an endpoint with what it needs and its handler; the handler's types
 * come from the endpoint.
 */
export function route<const E extends EndpointSpec>(
  endpoint: E,
  permission: Permission,
  handle: (context: RouteContext<E>) => Result<E> | Promise<Result<E>>,
  options: { refused?: Route['refused']; writes?: Writes } = {},
): Route {
  const writes =
    endpoint.method === 'GET'
      ? undefined
      : (options.writes ?? (endpoint.idempotent ? 'settles' : 'in-transaction'));
  return { endpoint, permission, handle, ...options, writes };
}

function isThenable(value: unknown): value is PromiseLike<unknown> {
  return typeof (value as { then?: unknown } | null)?.then === 'function';
}

/** A route's response did not match its schema: a bug in the server, found by the tests. */
export class ResponseMismatch extends Error {
  override name = 'ResponseMismatch';
}

export interface MountOptions {
  /** who is making each request */
  gate: Gate;
  /** where the policy finds roles, and what each route's path points at */
  db: Db;
  /** where uploads are staged */
  blobs: BlobStore;
  maxUploadBytes: number;
  /** refuse a request the rate limits do not allow, once signed in and before its body is read (D15) */
  limit?: (endpoint: EndpointSpec, req: Request, res: Response) => void;
  /** check every JSON response against its schema (tests; it costs time on large pages) */
  checkResponses: boolean;
  /** told of each route as it is handled, so a test can see which routes it reached */
  onRoute?: (endpoint: EndpointSpec) => void;
}

/** The pattern a route matched, for the access log. */
export function routeOf(res: Response): string | undefined {
  const value: unknown = res.locals.route;
  return typeof value === 'string' ? value : undefined;
}

/** Parse one part of a request; a value that does not fit is a 400 naming each field. */
function parse<S extends z.ZodType>(
  schema: S | undefined,
  value: unknown,
): z.output<S> | undefined {
  if (!schema) return undefined;
  const parsed = schema.safeParse(value);
  if (parsed.success) return parsed.data;
  const fields = fieldIssues(parsed.error);
  const fieldCount = issueCount(parsed.error);
  throw new HttpError('invalid_request', issueSummary(fields, fieldCount), { fields, fieldCount });
}

/**
 * The body, refused before it is parsed when a map in it has more keys than the endpoint allows
 * (`entriesAtMost`): one problem, with how many it has, never one for each of its values.
 */
function withinEntries(endpoint: EndpointSpec, body: unknown): unknown {
  if (!endpoint.entriesAtMost || !isRecord(body)) return body;
  for (const [field, most] of Object.entries(endpoint.entriesAtMost)) {
    const value = body[field];
    if (!isRecord(value)) continue;
    const count = Object.keys(value).length;
    if (count <= most) continue;
    const fields = [
      {
        path: field,
        message: `must have at most ${most.toLocaleString('en-US')} entries (it has ${count.toLocaleString('en-US')})`,
      },
    ];
    throw new HttpError('invalid_request', issueSummary(fields), { fields, fieldCount: 1 });
  }
  return body;
}

/** The JSON or multipart body; express.json leaves `req.body` undefined when there is none. */
function bodyOf(req: Request): unknown {
  return req.body === undefined ? {} : req.body;
}

function sendFile(res: Response, reply: FileReply): void {
  res.setHeader('Content-Type', reply.type);
  res.setHeader('Content-Disposition', attachmentHeader(reply.name));
  res.send(reply.bytes);
}

/** A Content-Disposition header that offers a download under `name`, made safe on every system. */
export function attachmentHeader(name: string): string {
  return `attachment; filename*=UTF-8''${encodeURIComponent(safeFileName(name))}`;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** Fields of `sent` missing from `kept` (what the schema let through): fields it does not declare. */
function undeclared(sent: unknown, kept: unknown, at: string): string[] {
  const path = (key: string | number): string => (at ? `${at}.${key}` : String(key));
  if (Array.isArray(sent) && Array.isArray(kept))
    return sent.flatMap((item, i) => undeclared(item, kept[i], path(i)));
  if (isRecord(sent) && isRecord(kept))
    return Object.keys(sent).flatMap((key) =>
      key in kept ? undeclared(sent[key], kept[key], path(key)) : [path(key)],
    );
  return [];
}

/**
 * Check a response against its schema, and that it has no field the schema
 * does not declare: one would reach the client unnoticed (a hash, an address
 * on a list of people), since zod only drops such fields from what it parses.
 */
function checkResponse(endpoint: EndpointSpec, sent: unknown): void {
  if (endpoint.response === 'file') return;
  const where = `${endpoint.method} ${endpoint.path}`;
  const parsed = endpoint.response.safeParse(sent);
  if (!parsed.success)
    throw new ResponseMismatch(`${where} answered with ${issueSummary(fieldIssues(parsed.error))}`);
  const extra = undeclared(sent, parsed.data, '');
  if (extra.length)
    throw new ResponseMismatch(
      `${where} answered with fields its schema does not declare: ${extra.slice(0, 5).join(', ')}`,
    );
}

/** What the guard settled about each request. */
interface Guarded {
  auth: Auth | null;
  params: unknown;
  found: Found[];
}
const guarded = new WeakMap<Response, Guarded>();

/** Refuse what `permission` does not allow; what the path points at, when it allows it. */
function authorize(permission: Permission, auth: Auth | null, params: unknown, db: Db): Found[] {
  if (permission.kind === 'public') return [];
  if (!auth) throw new HttpError('unauthenticated', 'Sign in to continue.');
  if (permission.kind === 'signed-in') return [];
  const actor = actorOf(db, auth.user.id);
  if (permission.kind === 'instance') {
    const workspaceCreation =
      db.instance.setting('workspace-creation') === 'admins' ? 'admins' : 'anyone';
    const refusal = decide(actor, permission.action, { type: 'instance', workspaceCreation });
    if (refusal) throw new HttpError('forbidden', refusal.reason);
    return [];
  }
  const things = findAll(permission.target, (params ?? {}) as Record<string, unknown>, db);
  for (const thing of things) {
    const refusal = decide(actor, permission.action, resourceOf(thing));
    // to someone outside the workspace, it is not there
    if (refusal?.hidden) throw new HttpError('not_found', permission.target.missing);
    if (refusal) throw new HttpError('forbidden', refusal.reason);
  }
  return things;
}

/** Name on the answer who it is for (`USER_HEADER`), or nobody. */
function answerFor(res: Response, userId: string | null): void {
  if (userId !== null) res.setHeader(USER_HEADER, userId);
  else res.removeHeader(USER_HEADER);
}

/**
 * A client that shows one person says so (`ACTING_AS_HEADER`): a tab still
 * showing someone who signed out in another tab, and whose browser is now
 * signed in as someone else, must not act as them. Checked before anything
 * else, on every route, so nothing is read, written or audited; an API token
 * is held to its owner the same way. Signed in as nobody, nothing can be done
 * as anyone: the request is answered as any signed-out one is (401 where a
 * sign-in is needed), so a tab whose session ended can sign in again.
 */
function actingAs(req: Request, auth: Auth | null): void {
  const shown = req.header(ACTING_AS_HEADER);
  if (shown === undefined || !auth || shown === auth.user.id) return;
  throw new HttpError(
    'signed_in_as_another',
    'This page was opened by someone who has since signed out here, and someone else signed in. Nothing was done. Reload to continue as the person signed in now.',
  );
}

/**
 * Who is asking, settled once per request: authenticated, named on the
 * answer (`USER_HEADER`), and a tab acting as someone else refused. The API
 * router does it first (`whoAsks`), so the answers no route makes (a path
 * with no route, the router's own errors) are held to it too; a route's
 * guard takes what was settled.
 */
function settleWho(gate: Gate, req: Request, res: Response): Auth | null {
  const settled = res.locals as { auth?: Auth | null };
  if (settled.auth !== undefined) return settled.auth;
  const auth = gate.authenticate(req, res);
  settled.auth = auth;
  if (auth) res.locals.userId = auth.user.id;
  answerFor(res, auth?.user.id ?? null);
  actingAs(req, auth);
  return auth;
}

/**
 * A download, an export or an evidence pack is made for the one who asks
 * (`forTheCaller`): a browser must say who its tab shows. A plain link carries
 * the cookie and not the header, so from a tab still showing someone who
 * signed out it would be made for whoever is signed in now. A token says who
 * it is by itself; a demo visitor without a session has nobody to be confused with.
 */
function madeForWhom(endpoint: EndpointSpec, req: Request, auth: Auth | null): void {
  if (auth?.via !== 'session' || !forTheCaller(endpoint)) return;
  if (req.header(ACTING_AS_HEADER) !== undefined) return;
  throw new HttpError(
    'acting_as_required',
    'This is made for the person who asks, and this request did not say who that is. Download it from the page in Countersign, which says who it shows.',
  );
}

/** Middleware for the API router, before any route: see `settleWho`. */
export function whoAsks(gate: Gate): RequestHandler {
  return (req, res, next) => {
    settleWho(gate, req, res);
    next();
  };
}

/**
 * The session or token a request came with, still there: ended meanwhile (signed out, a
 * password reset, a token revoked), the write that relied on it is refused.
 */
function stillSignedIn(auth: Auth | null, db: Db): void {
  if (auth?.via === 'session' && !db.sessions.held(auth.sessionId, auth.user.id))
    throw new HttpError(
      'unauthenticated',
      'You were signed out while this was being done, so it was not saved. Sign in, then try again.',
    );
  if (auth?.via === 'token' && db.apiTokens.get(auth.tokenId)?.userId !== auth.user.id)
    throw new HttpError(
      'unauthenticated',
      'The API token was revoked while this was being done, so it was not saved.',
    );
}

/**
 * Settle who is asking and refuse what the endpoint's access or the route's
 * permission does not allow, before reading the query or the body.
 */
function guard(r: Route, gate: Gate, db: Db): RequestHandler {
  const { endpoint } = r;
  return (req: Request, res: Response, next: NextFunction) => {
    res.locals.route = `${endpoint.method} /api${endpoint.path}`;
    // the answer names who it is for, and a tab that shows someone else is refused first
    const auth = settleWho(gate, req, res);
    madeForWhom(endpoint, req, auth);
    // let through, so far: the session or token is now used, and not before
    gate.seen(req);
    // only what a token authenticated is exempt (D6), whatever the headers say
    if (auth?.via !== 'token') checkSameOrigin(req, gate.origin(req));
    admit(endpoint, auth);
    const params = parse(endpoint.params, req.params);
    let found: Found[];
    try {
      found = authorize(r.permission, auth, params, db);
    } catch (error) {
      if (r.refused && error instanceof HttpError && error.code === 'forbidden') {
        const client = gate.client(req);
        r.refused(
          { params, audit: (entry) => audit(db, auth?.user.id ?? null, client, entry) },
          error,
        );
      }
      throw error;
    }
    // the same check, for a write that comes after the engine's work (stillAllowed)
    const request = currentRequest();
    // the engine's turns go to workspaces first (pool.ts)
    const workspace = found[0]?.workspace.id;
    if (request && workspace !== undefined) request.workspace = String(workspace);
    if (request)
      request.recheck = () => {
        stillSignedIn(auth, db);
        void authorize(r.permission, auth, params, db);
      };
    guarded.set(res, { auth, params, found });
    next();
  };
}

function handlerFor(r: Route, options: MountOptions): RequestHandler {
  const { endpoint } = r;
  const { gate, db } = options;
  return async (req: Request, res: Response) => {
    options.onRoute?.(endpoint);
    const { auth, params, found } = guarded.get(res) ?? {
      auth: null,
      params: undefined,
      found: [],
    };
    const actor = (): string => {
      if (!auth) throw new HttpError('unauthenticated', 'Sign in to continue.');
      return auth.user.id;
    };
    const client = gate.client(req);
    const context: RouteContext<EndpointSpec> = {
      params,
      query: parse(endpoint.query, req.query),
      body: parse(endpoint.body, withinEntries(endpoint, bodyOf(req))),
      files: uploadsOf(req),
      auth,
      actor,
      who: () => actorOf(db, actor()),
      found,
      audit: (entry) => audit(db, auth?.user.id ?? null, client, entry),
      client,
      origin: gate.origin(req),
      signIn: (userId) => {
        gate.signIn(req, res, userId, auth);
        answerFor(res, userId);
      },
      signOut: () => {
        gate.signOut(req, res, auth);
        answerFor(res, null);
      },
      attachment: (name) => {
        // a download is made for the one who asks, and only such a route is held to that (forTheCaller)
        if (!forTheCaller(endpoint))
          throw new ResponseMismatch(
            `${endpoint.method} ${endpoint.path} offers a download but is not declared as made for the caller`,
          );
        res.setHeader('Content-Disposition', attachmentHeader(name));
      },
      onCommit: (answer) => {
        toAnswer = answer as (written: unknown) => unknown;
      },
      committed: () => {
        if (answered === undefined)
          throw new Error(`${endpoint.method} ${endpoint.path} wrote nothing it could answer with`);
        return new RawJson(answered);
      },
    };
    let toAnswer: ((written: unknown) => unknown) | undefined;
    let answered: Buffer | undefined;
    for (const field of endpoint.files ?? [])
      if (!(field in context.files))
        throw new HttpError('invalid_request', 'Choose a file to upload.', {
          fields: [{ path: field, message: 'is required' }],
        });
    // asked again with a key: the first answer, or the first request still running
    const key = endpoint.idempotent ? keyOf(req) : undefined;
    let claim: KeyClaim | undefined;
    if (key !== undefined) {
      const hash = requestHash(
        `${endpoint.method} ${endpoint.path}`,
        params,
        context.body,
        context.files,
      );
      claim = { userId: actor(), key, hash, now: Date.now() };
      if (claimKey(db, res, claim)) {
        if (endpoint.files?.length) await discardUploads(options.blobs, req).catch(() => undefined);
        return;
      }
    }
    // in the transaction that writes: the answer, and with a key, the answer kept
    const request = currentRequest();
    if (request)
      request.settle = (written) => {
        if (!toAnswer) return;
        const body = jsonBody(toAnswer(written));
        // a reply the schema refuses is refused before the write commits, not after
        if (options.checkResponses) checkResponse(endpoint, JSON.parse(body.toString('utf8')));
        // the workspace it was written in: the kept body is given only to who may still open it
        if (claim)
          keepAnswer(db, claim, found[0]?.workspace.id ?? null, 200, body.toString('utf8'));
        answered = body;
      };
    let result;
    try {
      if (r.writes === 'in-transaction')
        // one transaction, with the answer checked before it commits
        [result, answered] = db.immediate(() => {
          const out = r.handle(context);
          if (isThenable(out)) {
            void Promise.resolve(out).catch(() => undefined);
            throw new Error(
              `${endpoint.method} ${endpoint.path} waits on work: declare it as settling its write`,
            );
          }
          if (out instanceof FileReply) return [out, undefined] as const;
          const body = jsonBody(out);
          if (options.checkResponses) checkResponse(endpoint, JSON.parse(body.toString('utf8')));
          return [out, body] as const;
        });
      else result = await r.handle(context);
      if (r.writes === 'settles' && answered === undefined)
        throw new Error(`${endpoint.method} ${endpoint.path} answered without settling its write`);
    } finally {
      // a claim the write did not settle is let go, whatever stopped it (a kept answer stays)
      if (key !== undefined) db.idempotency.release(actor(), key);
      // what the handler did not adopt into the store goes; a failure leaves it to housekeeping
      if (endpoint.files?.length) await discardUploads(options.blobs, req).catch(() => undefined);
    }
    if (endpoint.response === 'file') {
      if (!(result instanceof FileReply))
        throw new ResponseMismatch(
          `${endpoint.method} ${endpoint.path} did not answer with a file`,
        );
      sendFile(res, result);
      return;
    }
    if (r.writes === 'in-transaction' && answered) {
      await sendJson(req, res, answered);
      return;
    }
    const body = jsonBody(result);
    // what the client gets is the JSON, so check what it reads
    if (options.checkResponses) checkResponse(endpoint, JSON.parse(body.toString('utf8')));
    await sendJson(req, res, body);
  };
}

/** A reply as JSON, with each RawJson field's bytes in its place. */
export function jsonBody(value: unknown): Buffer {
  if (value instanceof RawJson) return Buffer.from(value.bytes);
  const raw: Uint8Array[] = [];
  // a marker no string in the reply can contain by chance, since its nonce is new each time
  const nonce = randomBytes(8).toString('hex');
  const text = JSON.stringify(value, (_key, v: unknown) =>
    v instanceof RawJson ? `\u0000${nonce}:${raw.push(v.bytes) - 1}` : v,
  );
  if (!raw.length) return Buffer.from(text);
  const marker = new RegExp(`"\\\\u0000${nonce}:(\\d+)"`, 'g');
  const parts: Uint8Array[] = [];
  let last = 0;
  for (const match of text.matchAll(marker)) {
    parts.push(Buffer.from(text.slice(last, match.index)), raw[Number(match[1])]);
    last = match.index + match[0].length;
  }
  parts.push(Buffer.from(text.slice(last)));
  return Buffer.concat(parts);
}

const METHODS = {
  GET: 'get',
  POST: 'post',
  PUT: 'put',
  PATCH: 'patch',
  DELETE: 'delete',
} as const;

/**
 * Read a multipart upload. Names are read as UTF-8, as browsers send them. A
 * body busboy cannot read (no boundary, cut short) is the client's mistake.
 */
function readUpload(
  files: readonly string[],
  { maxUploadBytes, blobs }: MountOptions,
): RequestHandler {
  const upload = multer({
    storage: stagingStorage(blobs),
    defParamCharset: 'utf8',
    limits: { fileSize: maxUploadBytes, files: files.length, fields: MAX_UPLOAD_FIELDS },
  }).fields(files.map((name) => ({ name, maxCount: 1 })));
  return (req, res, next) => {
    // and if the request ends before its handler runs (refused, or cut off), when it closes
    res.on('close', () => {
      discardUploads(blobs, req).catch(() => undefined);
    });
    upload(req, res, (err?: unknown) => {
      if (err === undefined || err instanceof MulterError) next(err);
      else
        next(new HttpError('invalid_request', 'The upload could not be read.', {}, { cause: err }));
    });
  };
}

/** Add every route to `router`. Two routes for the same method and path are a mistake. */
export function mountRoutes(router: Router, routes: readonly Route[], options: MountOptions): void {
  const seen = new Set<string>();
  for (const r of routes) {
    const { method, path, files } = r.endpoint;
    const key = `${method} ${path}`;
    if (seen.has(key)) throw new Error(`Two routes for ${key}`);
    seen.add(key);
    // the guard names the route for the log before anything else can refuse the request
    const handlers: RequestHandler[] = [guard(r, options.gate, options.db)];
    const { limit } = options;
    if (limit)
      handlers.push((req, res, next) => {
        limit(r.endpoint, req, res);
        next();
      });
    if (files?.length) handlers.push(readUpload(files, options));
    else if (r.endpoint.body) handlers.push(readJson);
    handlers.push(handlerFor(r, options));
    router[METHODS[method]](path, ...handlers);
  }
}

/** The answer of an endpoint that succeeds without a record to return. */
export const OK: Ok = { ok: true };
