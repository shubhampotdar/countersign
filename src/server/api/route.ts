/**
 * Routes as data. Each route pairs an endpoint of the contract
 * (src/shared/api) with the function that handles it; `mountRoutes` turns
 * the list into Express routes that check every request against the
 * endpoint's schemas before the handler sees it. A handler receives its
 * parameters, query and body already parsed and typed, and returns what the
 * endpoint's response schema describes, or a `FileReply` for a download.
 */
import type { Request, RequestHandler, Response, Router } from 'express';
import multer from 'multer';
import type { z } from 'zod';
import type { Ok } from '../../shared/api/common';
import type { Body, EndpointSpec, Params, Query } from '../../shared/api/endpoint';
import { fieldIssues, issueSummary } from '../../shared/api/issues';
import { HttpError } from '../errors';
import { safeFileName } from '../text';

/** The text fields a multipart upload may carry besides its files. */
const MAX_UPLOAD_FIELDS = 10;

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
  /** the id of the person making the request */
  actor(): string;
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
  /** who is acting on a request; throws when nobody may act */
  actor: (req: Request, res: Response) => string;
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

function checkResponse(endpoint: EndpointSpec, data: unknown): void {
  if (endpoint.response === 'file') return;
  // what the client gets is the JSON, so check what survives JSON
  const sent: unknown = data === undefined ? undefined : JSON.parse(JSON.stringify(data));
  const parsed = endpoint.response.safeParse(sent);
  if (!parsed.success)
    throw new ResponseMismatch(
      `${endpoint.method} ${endpoint.path} answered with ${issueSummary(fieldIssues(parsed.error))}`,
    );
}

function handlerFor(r: Route, options: MountOptions): RequestHandler {
  const { endpoint } = r;
  return async (req: Request, res: Response) => {
    res.locals.route = `${endpoint.method} /api${endpoint.path}`;
    options.onRoute?.(endpoint);
    const context: RouteContext<EndpointSpec> = {
      params: parse(endpoint.params, req.params),
      query: parse(endpoint.query, req.query),
      body: parse(endpoint.body, bodyOf(req)),
      files: uploadsOf(req),
      actor: () => options.actor(req, res),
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

/** Add every route to `router`. Two routes for the same method and path are a mistake. */
export function mountRoutes(router: Router, routes: readonly Route[], options: MountOptions): void {
  const seen = new Set<string>();
  for (const r of routes) {
    const { method, path, files } = r.endpoint;
    const key = `${method} ${path}`;
    if (seen.has(key)) throw new Error(`Two routes for ${key}`);
    seen.add(key);
    const handlers: RequestHandler[] = [];
    if (files?.length)
      handlers.push(
        multer({
          storage: multer.memoryStorage(),
          limits: {
            fileSize: options.maxUploadBytes,
            files: files.length,
            fields: MAX_UPLOAD_FIELDS,
          },
        }).fields(files.map((name) => ({ name, maxCount: 1 }))),
      );
    handlers.push(handlerFor(r, options));
    router[METHODS[method]](path, ...handlers);
  }
}

/** The answer of an endpoint that succeeds without a record to return. */
export const OK: Ok = { ok: true };
