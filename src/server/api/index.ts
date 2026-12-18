/**
 * The JSON API under /api: every route of the contract, mounted from the
 * route groups in this folder, and one error shape for every failure
 * (`ErrorBody` in src/shared/api/common.ts). Writes from other sites are
 * refused by each route once it knows how the request was authenticated
 * (D6, route.ts), and each route declares what it needs (D8, access.ts). The
 * demo's routes exist only in the demo, and administration only outside it (D9).
 */
import express, { type NextFunction, type Request, type Response } from 'express';
import { MulterError } from 'multer';
import type { EndpointSpec } from '../../shared/api/endpoint';
import { ERROR_STATUS, type ErrorBody } from '../../shared/api/common';
import * as crApi from '../../shared/api/change-requests';
import * as draftsApi from '../../shared/api/drafts';
import * as evidenceApi from '../../shared/api/evidence';
import * as versionsApi from '../../shared/api/versions';
import * as workspacesApi from '../../shared/api/workspaces';
import type { IdentityCore, LimitName } from '../auth/core';
import { addressKey } from '../auth/rate-limit';
import { accountRoot, workspaceGroup } from '../auth/responsible';
import type { Db } from '../db';
import { currentRequest } from '../work/request-context';
import type { Gate } from '../auth/gate';
import { demoRoutes } from '../demo/routes';
import { adminRoutes } from './admin';
import { idleWebhooks, type WebhookControl } from '../background';
import { checkRoutes } from './checks';
import { notificationRoutes } from './notifications';
import { webhookRoutes } from './webhooks';
import { engineRefusal, HttpError } from '../errors';
import { errorFields, type Logger } from '../log';
import type { Workflow } from '../workflow';
import { changeRequestRoutes } from './change-requests';
import { draftRoutes } from './drafts';
import { fileRoutes } from './files';
import { identityRoutes } from './identity';
import { instanceRoutes } from './instance';
import { invitationRoutes } from './invitations';
import { keyRoutes } from './keys';
import { memberRoutes } from './members';
import { mountRoutes, ResponseMismatch, type Route, whoAsks } from './route';
import { sessionRoutes } from './sessions';
import { tokenRoutes } from './tokens';
import { versionRoutes } from './versions';
import { workspaceRoutes } from './workspaces';

const MEGABYTE = 1024 * 1024;

export interface ApiOptions {
  wf: Workflow;
  /** the webhook sender; idle by default */
  webhooks?: WebhookControl;
  identity: IdentityCore;
  gate: Gate;
  log: Logger;
  maxUploadBytes: number;
  /** the server's version, for /api/instance */
  version: string;
  /** the sample files of the demo */
  examplesDir: string;
  /** check every JSON response against its schema, and say what did not match (tests only) */
  checkResponses: boolean;
  onRoute?: (endpoint: EndpointSpec) => void;
}

/** Every route of the API; the demo's only in the demo, administration only outside it. */
export function apiRoutes(
  options: Pick<
    ApiOptions,
    'wf' | 'identity' | 'log' | 'examplesDir' | 'maxUploadBytes' | 'version' | 'webhooks'
  >,
): Route[] {
  const { wf, identity, log } = options;
  return [
    ...instanceRoutes(identity, options),
    ...identityRoutes(identity),
    ...sessionRoutes(identity),
    ...tokenRoutes(identity),
    ...invitationRoutes(identity),
    ...memberRoutes(identity),
    ...workspaceRoutes(wf, identity),
    ...fileRoutes(wf),
    ...draftRoutes(wf),
    ...versionRoutes(wf),
    ...changeRequestRoutes(wf, log),
    ...notificationRoutes(wf, identity),
    ...checkRoutes(wf),
    ...keyRoutes(wf),
    // the demo has no webhooks: nothing it does should reach another system
    ...(identity.settings.demo
      ? demoRoutes(wf, identity, options.examplesDir)
      : [...adminRoutes(identity), ...webhookRoutes(wf, options.webhooks ?? idleWebhooks())]),
  ];
}

type Described = Omit<ErrorBody, 'requestId'>;

/** The HTTP status a library set on an error it threw, if any. */
function statusOf(err: unknown): number | undefined {
  const { status, statusCode } = (err ?? {}) as { status?: unknown; statusCode?: unknown };
  const value = status ?? statusCode;
  return typeof value === 'number' && Number.isInteger(value) ? value : undefined;
}

/** Turn whatever was thrown into an error code and words that are safe to show. */
function describeError(err: unknown, maxUploadBytes: number, exposeBugs: boolean): Described {
  if (err instanceof HttpError) return { code: err.code, error: err.message, ...err.extra };
  // a stored file the engine now refuses, for example after a limit was lowered
  const refusal = engineRefusal(err);
  if (refusal) return { code: refusal.code, error: refusal.message };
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
  // the router's own (a path with a broken %-escape) and libraries' errors carry a 4xx status
  const status = statusOf(err);
  if (status === 413) return { code: 'too_large', error: 'The request is too large.' };
  if (err instanceof URIError && status === 400)
    return { code: 'invalid_request', error: 'The address has a broken %-escape.' };
  if (status !== undefined && status >= 400 && status < 500)
    return { code: 'invalid_request', error: 'The request could not be read.' };
  if (exposeBugs && err instanceof ResponseMismatch)
    return { code: 'internal', error: err.message };
  return {
    code: 'internal',
    error: 'Something went wrong on the server. The details are in the server log.',
  };
}

/**
 * The API's router. `routes` are every route of the API; a test may pass
 * them with other handlers, to check what the route layer does before one runs.
 */
/** One limit, as the hook uses it: the person's key is already given. */
interface PersonLimit {
  take(key: string): void;
  check(key: string): void;
  charge(key: string, n: number): void;
}

/**
 * The limits as the hook counts them: the person's, and in the demo, where one address may act as
 * each sample person in turn, the address's too, at DEMO_ADDRESS_TIMES one person's.
 */
function demoAware(
  identity: IdentityCore,
  demo: boolean,
  address: string,
  person: string,
): Record<LimitName, PersonLimit> {
  const at = addressKey(address);
  if (!demo || person === at) return identity.limits;
  const both = (name: LimitName): PersonLimit => {
    const mine = identity.limits[name];
    const everyone = identity.addressLimits[name];
    return {
      take: (key) => {
        everyone.check(at);
        mine.take(key);
        everyone.take(at);
      },
      check: (key) => {
        everyone.check(at);
        mine.check(key);
      },
      charge: (key, n) => {
        mine.charge(key, n);
        everyone.charge(at, n);
      },
    };
  };
  return Object.fromEntries(
    Object.keys(identity.limits).map((name) => [name, both(name as LimitName)]),
  ) as Record<LimitName, PersonLimit>;
}

/**
 * Whose turn a request's engine work takes and whose queue it counts in (work/pool.ts): an account
 * goes by the person responsible for it, and its work in a workspace by the person responsible
 * for that, so accounts and workspaces one person makes share that person's turn. In the demo, and
 * without an account, the visitor, by their address together.
 */
export function engineOwner(
  db: Db,
  demo: boolean,
  gate: Gate,
  req: Request,
  res: Response,
  workspace: string | undefined,
): { line: string; group: string } {
  const userId: unknown = res.locals.userId;
  if (demo || typeof userId !== 'string') {
    const line = personKey(demo, gate, req, res);
    return { line, group: `a:${addressKey(gate.client(req).address)}` };
  }
  const root = `r:${accountRoot(db, userId)}`;
  return {
    line: root,
    group: workspace === undefined ? root : workspaceGroup(db, Number(workspace)),
  };
}

/**
 * Who a request is from, for its limits and its share of the engine: the
 * account, or the address without one. In the demo, whose visitors share its
 * sample people, the address, and the sample person a visitor chose there
 * (a demo session): people switched between in one browser are each counted
 * as themselves, and never with another visitor's.
 */
export function personKey(demo: boolean, gate: Gate, req: Request, res: Response): string {
  const userId: unknown = res.locals.userId;
  if (typeof userId === 'string' && !demo) return `user:${userId}`;
  const address = addressKey(gate.client(req).address);
  const { auth } = res.locals as { auth?: { via: string } | null };
  return demo && typeof userId === 'string' && auth?.via === 'session'
    ? `${address} as user:${userId}`
    : address;
}

/** Saving a new draft version: each one costs engine work and a stored file. */
const EDITS: ReadonlySet<EndpointSpec> = new Set([
  draftsApi.editWorkbookDraft,
  draftsApi.editDocumentDraft,
  draftsApi.uploadDraftVersion,
  draftsApi.rebaseDraft,
]);

/** Writes limited for each person, after the access check, by the limit each counts against. */
const WRITES: ReadonlyMap<EndpointSpec, LimitName> = new Map<EndpointSpec, LimitName>([
  [crApi.addComment, 'comments'],
  [crApi.review, 'reviews'],
  [workspacesApi.createWorkspace, 'createWorkspace'],
]);

/** Reads limited for each person, by the limit each counts against. */
const READS: ReadonlyMap<EndpointSpec, LimitName> = new Map<EndpointSpec, LimitName>([
  [crApi.getConflict, 'conflictReads'],
  [evidenceApi.getEvidence, 'evidencePacks'],
  [evidenceApi.getEvidenceList, 'evidencePages'],
  [crApi.getMergedDiff, 'mergedDiffs'],
  [versionsApi.getSheetWindow, 'sheetWindows'],
  [versionsApi.getCellText, 'sheetWindows'],
  [versionsApi.traceCell, 'traces'],
  [versionsApi.findInComparison, 'finds'],
  [versionsApi.compareVersions, 'comparisons'],
  [crApi.getChangeRequestDiff, 'comparisons'],
  [versionsApi.changesSince, 'comparisons'],
  [versionsApi.viewVersion, 'comparisons'],
]);

export function apiRouter(
  options: ApiOptions,
  routes: readonly Route[] = apiRoutes(options),
): express.Router {
  const { log, maxUploadBytes, gate } = options;
  const router = express.Router();
  // who asks, named on every answer under /api, the ones no route makes included
  router.use(whoAsks(gate));
  // HEAD is answered only where a route declares it, and none does (\`Method\`): Express would
  // answer it with the GET route, which may write (an audit export nobody received). On a path a
  // route has, 405 and the methods it allows; on any other, unknown
  const paths = routes.map(({ endpoint }) => ({
    pattern: new RegExp(
      `^${endpoint.path.replaceAll('.', '\\.').replace(/:\w+/g, '[^/]+')}/?$`,
      'i',
    ),
    method: endpoint.method,
  }));
  router.use((req: Request, res: Response, next: NextFunction) => {
    if (req.method !== 'HEAD') return next();
    const allowed = [
      ...new Set(paths.filter((p) => p.pattern.test(req.path)).map((p) => p.method)),
    ];
    if (!allowed.length) throw notFound(req);
    res.status(405).set('Allow', allowed.join(', ')).end();
  });
  mountRoutes(router, routes, {
    gate,
    db: options.wf.db,
    blobs: options.wf.blobs,
    maxUploadBytes,
    checkResponses: options.checkResponses,
    onRoute: options.onRoute,
    limit: (endpoint, req, res) => {
      const { demo } = options.identity.settings;
      const person = personKey(demo, gate, req, res);
      const limits = demoAware(options.identity, demo, gate.client(req).address, person);
      const asking = currentRequest();
      // whose turn the engine's work takes (auth/responsible.ts), now the workspace is known
      if (asking)
        Object.assign(asking, engineOwner(options.wf.db, demo, gate, req, res, asking.workspace));
      if (endpoint.files?.length) limits.uploads.take(person);
      if (endpoint === workspacesApi.compareFiles) limits.compare.take(person);
      if (EDITS.has(endpoint)) limits.edits.take(person);
      const write = WRITES.get(endpoint);
      if (write) limits[write].take(person);
      if (endpoint === draftsApi.previewRebase || endpoint === draftsApi.getRebaseConflict)
        limits.rebasePreviews.take(person);
      const read = READS.get(endpoint);
      if (read) {
        limits[read].take(person);
        // the files the engine had to read again for them, apart from how often they ask
        limits.parses.check(person);
        const request = currentRequest();
        if (request) request.chargeParses = (parsed) => limits.parses.charge(person, parsed);
        // folding a sheet for a search counts as searches, never against the other reads
        if (request && read === 'finds')
          request.chargeFinds = (folded) => limits.finds.charge(person, folded);
      }
    },
  });
  router.use((req: Request) => {
    throw notFound(req);
  });
  router.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    const described = describeError(err, maxUploadBytes, options.checkResponses);
    if (described.code === 'internal') {
      // a mismatch names fields, never values; anything else may quote a file, so only its stack is logged
      const mismatch = err instanceof ResponseMismatch ? err.message : undefined;
      log.error('Request failed', { requestId: requestIdOf(res), mismatch, ...errorFields(err) });
    } else if (err instanceof HttpError && err.cause !== undefined) {
      // a refusal with an unexpected cause underneath, such as a file the engine failed on
      log.warn('Request refused', { requestId: requestIdOf(res), ...errorFields(err.cause) });
    }
    if (res.headersSent) return;
    if (err instanceof HttpError && err.retryAfterSeconds !== undefined)
      res.setHeader('Retry-After', String(err.retryAfterSeconds));
    res.status(ERROR_STATUS[described.code]).json({ ...described, requestId: requestIdOf(res) });
  });
  return router;
}

/** What a request no route answers gets. */
function notFound(req: Request): HttpError {
  return new HttpError('not_found', `No API route for ${req.method} ${req.path}`);
}

/** The id the request middleware gave this request. */
export function requestIdOf(res: Response): string {
  const value: unknown = res.locals.requestId;
  return typeof value === 'string' ? value : '';
}
