/**
 * The JSON API under /api. Routes are grouped by the record they act on;
 * each validates its input with the readers in http.ts and calls the
 * workflow. Every failure is answered as `{ error: string, ...details }`.
 */
import express, { type NextFunction, type Request, type Response } from 'express';
import { MulterError } from 'multer';
import { HttpError } from '../errors';
import type { Workflow } from '../workflow';
import { changeRequestRoutes } from './change-requests';
import { draftRoutes } from './drafts';
import { fileRoutes } from './files';
import { MAX_UPLOAD_BYTES } from './http';
import { versionRoutes } from './versions';
import { workspaceRoutes } from './workspaces';

/** JSON bodies are small (comments, cell edits); files arrive as multipart uploads. */
const JSON_BODY_LIMIT = '5mb';

/** Turn whatever was thrown into a status and a message that is safe to show. */
function describeError(err: unknown): { status: number; body: Record<string, unknown> } {
  if (err instanceof HttpError)
    return { status: err.status, body: { error: err.message, ...err.extra } };
  if (err instanceof MulterError) {
    const tooLarge = err.code === 'LIMIT_FILE_SIZE';
    const message = tooLarge
      ? `The file is larger than ${MAX_UPLOAD_BYTES / 1024 / 1024} MB.`
      : `The upload was not accepted: ${err.message}.`;
    return { status: tooLarge ? 413 : 400, body: { error: message } };
  }
  // body-parser marks its own errors (malformed JSON, body too large) with a 4xx status
  const status = (err as { status?: unknown } | null)?.status;
  if (typeof status === 'number' && status >= 400 && status < 500) {
    const message =
      status === 413 ? 'The request is too large.' : 'The request body is not valid JSON.';
    return { status, body: { error: message } };
  }
  return {
    status: 500,
    body: { error: 'Something went wrong on the server. The details are in the server log.' },
  };
}

export function apiRouter(wf: Workflow): express.Router {
  const r = express.Router();
  r.use(express.json({ limit: JSON_BODY_LIMIT }));

  workspaceRoutes(r, wf);
  fileRoutes(r, wf);
  draftRoutes(r, wf);
  versionRoutes(r, wf);
  changeRequestRoutes(r, wf);

  r.use((req: Request) => {
    throw new HttpError(404, `No API route for ${req.method} ${req.path}`);
  });
  r.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    const { status, body } = describeError(err);
    if (status >= 500) console.error(err);
    res.status(status).json(body);
  });
  return r;
}
