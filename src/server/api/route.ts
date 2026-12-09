/**
 * Routes as data. Each route pairs an endpoint of the contract
 * (src/shared/api) with the function that handles it; `mountRoutes` turns
 * the list into Express routes that check every request against the
 * endpoint's schemas before the handler sees it. Who is asking is settled
 * first, and the endpoint's access checked, before any of the request is read
 * (an upload included). A handler receives its parameters, query and body
 * already parsed and typed, and returns what the endpoint's response schema
 * describes, or a `FileReply` for a download.
 */
import express, {
  type NextFunction,
  type Request,
  type RequestHandler,
  type Response,
  type Router,
} from 'express';
import multer, { MulterError } from 'multer';
import type { z } from 'zod';
import type { Ok } from '../../shared/api/common';
import type { Body, EndpointSpec, Params, Query } from '../../shared/api/endpoint';
import { fieldIssues, issueSummary } from '../../shared/api/issues';
import type { Client } from '../auth/core';
import { checkSameOrigin } from '../auth/cross-site';
import { admit, type Auth, type Gate } from '../auth/gate';
import { HttpError } from '../errors';
import { safeFileName } from '../text';

/** The text fields a multipart upload may carry besides its files. */
const MAX_UPLOAD_FIELDS = 10;
/** JSON bodies are small (comments, cell edits); files arrive as multipart uploads. */
const JSON_BODY_LIMIT = '5mb';
const readJson = express.json({ limit: JSON_BODY_LIMIT });

/** A file from a multipart upload, kept in memory: the engine needs the whole file to parse it. */
export interface UploadedFile {
  name: string;
  buffer: Buffer;
}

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
}

type Result<E extends EndpointSpec> = E['response'] extends z.ZodType
  ? z.output<E['response']>
  : FileReply;

export interface Route {
  readonly endpoint: EndpointSpec;
  /** declared as a method so a route of any endpoint fits in one list */
  handle(context: RouteContext<EndpointSpec>): unknown;
}

/** Pair an endpoint with its handler; the handler's types come from the endpoint. */
export function route<const E extends EndpointSpec>(
  endpoint: E,
  handle: (context: RouteContext<E>) => Result<E> | Promise<Result<E>>,
): Route {
  return { endpoint, handle };
}

/** A route's response did not match its schema: a bug in the server, found by the tests. */
export class ResponseMismatch extends Error {
  override name = 'ResponseMismatch';
}

export interface MountOptions {
  /** who is making each request */
  gate: Gate;
  maxUploadBytes: number;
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
  throw new HttpError('invalid_request', issueSummary(fields), { fields });
}

/** The JSON or multipart body; express.json leaves `req.body` undefined when there is none. */
function bodyOf(req: Request): unknown {
  return req.body === undefined ? {} : req.body;
}

function uploadsOf(req: Request): Record<string, UploadedFile> {
  const files: Record<string, UploadedFile> = {};
  if (!req.files || Array.isArray(req.files)) return files;
  for (const [field, [file]] of Object.entries(req.files))
    if (file) files[field] = { name: file.originalname, buffer: file.buffer };
  return files;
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
function checkResponse(endpoint: EndpointSpec, data: unknown): void {
  if (endpoint.response === 'file') return;
  const where = `${endpoint.method} ${endpoint.path}`;
  // what the client gets is the JSON, so check what survives JSON
  const sent: unknown = data === undefined ? undefined : JSON.parse(JSON.stringify(data));
  const parsed = endpoint.response.safeParse(sent);
  if (!parsed.success)
    throw new ResponseMismatch(`${where} answered with ${issueSummary(fieldIssues(parsed.error))}`);
  const extra = undeclared(sent, parsed.data, '');
  if (extra.length)
    throw new ResponseMismatch(
      `${where} answered with fields its schema does not declare: ${extra.slice(0, 5).join(', ')}`,
    );
}

/** Who each request is from, as the guard found it. */
const authOf = new WeakMap<Response, Auth | null>();

/** Settle who is asking and refuse what the endpoint's access does not allow, before reading anything. */
function guard(endpoint: EndpointSpec, gate: Gate): RequestHandler {
  return (req: Request, res: Response, next: NextFunction) => {
    res.locals.route = `${endpoint.method} /api${endpoint.path}`;
    const auth = gate.authenticate(req, res);
    if (auth) res.locals.userId = auth.user.id;
    authOf.set(res, auth);
    // only what a token authenticated is exempt (D6), whatever the headers say
    if (auth?.via !== 'token') checkSameOrigin(req, gate.origin(req));
    admit(endpoint, auth);
    next();
  };
}

function handlerFor(r: Route, options: MountOptions): RequestHandler {
  const { endpoint } = r;
  const { gate } = options;
  return async (req: Request, res: Response) => {
    options.onRoute?.(endpoint);
    const auth = authOf.get(res) ?? null;
    const context: RouteContext<EndpointSpec> = {
      params: parse(endpoint.params, req.params),
      query: parse(endpoint.query, req.query),
      body: parse(endpoint.body, bodyOf(req)),
      files: uploadsOf(req),
      auth,
      actor: () => {
        if (!auth) throw new HttpError('unauthenticated', 'Sign in to continue.');
        return auth.user.id;
      },
      client: gate.client(req),
      origin: gate.origin(req),
      signIn: (userId) => gate.signIn(req, res, userId, auth),
      signOut: () => gate.signOut(req, res, auth),
      attachment: (name) => res.setHeader('Content-Disposition', attachmentHeader(name)),
    };
    for (const field of endpoint.files ?? [])
      if (!(field in context.files))
        throw new HttpError('invalid_request', 'Choose a file to upload.', {
          fields: [{ path: field, message: 'is required' }],
        });
    const result = await r.handle(context);
    if (endpoint.response === 'file') {
      if (!(result instanceof FileReply))
        throw new ResponseMismatch(
          `${endpoint.method} ${endpoint.path} did not answer with a file`,
        );
      sendFile(res, result);
      return;
    }
    if (options.checkResponses) checkResponse(endpoint, result);
    res.json(result);
  };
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
function readUpload(files: readonly string[], maxUploadBytes: number): RequestHandler {
  const upload = multer({
    storage: multer.memoryStorage(),
    defParamCharset: 'utf8',
    limits: { fileSize: maxUploadBytes, files: files.length, fields: MAX_UPLOAD_FIELDS },
  }).fields(files.map((name) => ({ name, maxCount: 1 })));
  return (req, res, next) => {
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
    const handlers: RequestHandler[] = [guard(r.endpoint, options.gate)];
    if (files?.length) handlers.push(readUpload(files, options.maxUploadBytes));
    else if (r.endpoint.body) handlers.push(readJson);
    handlers.push(handlerFor(r, options));
    router[METHODS[method]](path, ...handlers);
  }
}

/** The answer of an endpoint that succeeds without a record to return. */
export const OK: Ok = { ok: true };
