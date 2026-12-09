/**
 * The JSON API under /api: every route of the contract, mounted from the
 * route groups in this folder, and one error shape for every failure
 * (`ErrorBody` in src/shared/api/common.ts).
 */
import express, { type NextFunction, type Request, type Response } from 'express';
import { MulterError } from 'multer';
import type { EndpointSpec } from '../../shared/api/endpoint';
import { ERROR_STATUS, type ErrorBody } from '../../shared/api/common';
import type { Db } from '../db';
import { demoRoutes } from '../demo/routes';
import { HttpError } from '../errors';
import { errorFields, type Logger } from '../log';
import type { Workflow } from '../workflow';
import { changeRequestRoutes } from './change-requests';
import { draftRoutes } from './drafts';
import { fileRoutes } from './files';
import { mountRoutes, ResponseMismatch, type Route } from './route';
import { versionRoutes } from './versions';
import { workspaceRoutes } from './workspaces';

/** JSON bodies are small (comments, cell edits); files arrive as multipart uploads. */
const JSON_BODY_LIMIT = '5mb';
const MEGABYTE = 1024 * 1024;

export interface ApiOptions {
  wf: Workflow;
  log: Logger;
  maxUploadBytes: number;
  /** the sample files of the demo */
  examplesDir: string;
  /** check every JSON response against its schema, and say what did not match (tests only) */
  checkResponses: boolean;
  onRoute?: (endpoint: EndpointSpec) => void;
}

/** Every route of the API. */
export function apiRoutes(wf: Workflow, log: Logger, examplesDir: string): Route[] {
  return [
    ...workspaceRoutes(wf),
    ...fileRoutes(wf),
    ...draftRoutes(wf),
    ...versionRoutes(wf),
    ...changeRequestRoutes(wf, log),
    ...demoRoutes(wf, examplesDir),
  ];
}

/**
 * Who is acting. There is no sign-in yet: the web app sends the person picked
 * in its header as `x-user-id`, and a request without one acts as the first
 * person.
 */
function actingUser(db: Db, req: Request, res: Response): string {
  const requested = req.header('x-user-id');
  const user = (requested && db.users.get(requested)) || db.users.first();
  if (!user) throw new HttpError('unavailable', 'There are no people yet. Run `npm run seed`.');
  res.locals.userId = user.id;
  return user.id;
}

type Described = Omit<ErrorBody, 'requestId'>;

/** Turn whatever was thrown into an error code and words that are safe to show. */
function describeError(err: unknown, maxUploadBytes: number, exposeBugs: boolean): Described {
  if (err instanceof HttpError) return { code: err.code, error: err.message, ...err.extra };
  if (err instanceof MulterError) {
    if (err.code === 'LIMIT_FILE_SIZE')
      return {
        code: 'too_large',
        error: `The file is larger than ${Math.round(maxUploadBytes / MEGABYTE)} MB.`,
      };
    if (err.code === 'LIMIT_UNEXPECTED_FILE')
      return { code: 'invalid_request', error: `Unexpected file field “${err.field ?? ''}”.` };
    return { code: 'invalid_request', error: `The upload was not accepted: ${err.message}.` };
  }
  // body-parser marks its own errors with a type
  const type = (err as { type?: unknown } | null)?.type;
  if (type === 'entity.too.large') return { code: 'too_large', error: 'The request is too large.' };
  if (type === 'entity.parse.failed')
    return { code: 'invalid_request', error: 'The request body is not valid JSON.' };
  if (typeof type === 'string')
    return { code: 'invalid_request', error: 'The request could not be read.' };
  if (exposeBugs && err instanceof ResponseMismatch)
    return { code: 'internal', error: err.message };
  return {
    code: 'internal',
    error: 'Something went wrong on the server. The details are in the server log.',
  };
}

export function apiRouter(options: ApiOptions): express.Router {
  const { wf, log, maxUploadBytes } = options;
  const router = express.Router();
  router.use(express.json({ limit: JSON_BODY_LIMIT }));
  mountRoutes(router, apiRoutes(wf, log, options.examplesDir), {
    actor: (req, res) => actingUser(wf.db, req, res),
    maxUploadBytes,
    checkResponses: options.checkResponses,
    onRoute: options.onRoute,
  });
  router.use((req: Request) => {
    throw new HttpError('not_found', `No API route for ${req.method} ${req.path}`);
  });
  router.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    const described = describeError(err, maxUploadBytes, options.checkResponses);
    if (described.code === 'internal') {
      // a mismatch names fields, never values; anything else may quote a file, so only its stack is logged
      const message = err instanceof ResponseMismatch ? err.message : undefined;
      log.error('Request failed', { requestId: requestIdOf(res), message, ...errorFields(err) });
    }
    if (res.headersSent) return;
    res.status(ERROR_STATUS[described.code]).json({ ...described, requestId: requestIdOf(res) });
  });
  return router;
}

/** The id the request middleware gave this request. */
export function requestIdOf(res: Response): string {
  const value: unknown = res.locals.requestId;
  return typeof value === 'string' ? value : '';
}
