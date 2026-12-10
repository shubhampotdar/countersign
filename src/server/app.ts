/**
 * The HTTP application: the JSON API under /api and the built web app for
 * every other path. The entry point (index.ts), the Vercel function and the
 * tests all build it here.
 */
import { randomBytes } from 'node:crypto';
import { existsSync } from 'node:fs';
import path from 'node:path';
import express, { type NextFunction, type Request, type Response } from 'express';
import type { EndpointSpec } from '../shared/api/endpoint';
import { apiRouter, personKey, requestIdOf } from './api';
import { requestContext } from './work/request-context';
import { routeOf } from './api/route';
import { Gate } from './auth/gate';
import type { Config } from './config';
import { hostCheck, noStore, securityHeaders } from './http/hardening';
import { probes } from './http/probes';
import { errorFields, type Logger } from './log';
import type { Services } from './services';
import { SERVER_VERSION } from './version';

/** The built assets have content hashes in their names; index.html is sent fresh each time. */
const STATIC_MAX_AGE = '1h';
/** A request id a proxy in front of the server may pass on; anything else is replaced. */
const INCOMING_REQUEST_ID = /^[\w.-]{1,64}$/;
const REQUEST_ID_BYTES = 8;

export interface AppOptions {
  config: Pick<Config, 'webDir' | 'maxUploadBytes' | 'baseUrl' | 'trustProxy' | 'host'>;
  services: Services;
  log: Logger;
  /** the sample files of the demo; default: examples/ in the working directory */
  examplesDir?: string;
  /** check every JSON response against its schema (tests only) */
  checkResponses?: boolean;
  /** told of each API route as it is handled (tests only) */
  onRoute?: (endpoint: EndpointSpec) => void;
  /** true once the server is shutting down, so /readyz turns traffic away */
  draining?: () => boolean;
}

/**
 * Give each request an id, send it back as X-Request-Id, and log one line
 * when the response is finished: the route's pattern (never the URL, which
 * can carry what should not be logged), the status and how long it took.
 */
function requestLog(log: Logger) {
  return (req: Request, res: Response, next: NextFunction): void => {
    const incoming = req.header('x-request-id');
    const requestId =
      incoming && INCOMING_REQUEST_ID.test(incoming)
        ? incoming
        : randomBytes(REQUEST_ID_BYTES).toString('hex');
    res.locals.requestId = requestId;
    res.setHeader('X-Request-Id', requestId);
    const started = process.hrtime.bigint();
    res.on('finish', () => {
      const isApi = req.originalUrl.startsWith('/api/') || req.originalUrl === '/api';
      const userId: unknown = res.locals.userId;
      const fields = {
        requestId,
        userId: typeof userId === 'string' ? userId : undefined,
        method: req.method,
        route: routeOf(res) ?? (isApi ? 'unmatched' : 'web'),
        status: res.statusCode,
        durationMs: Number((process.hrtime.bigint() - started) / 1000n) / 1000,
      };
      // the web app's files are many and dull; the API is what an operator reads
      if (isApi) log.info('Request', fields);
      else log.debug('Request', fields);
    });
    next();
  };
}

/** Answer anything outside /api that failed in plain words; never send a stack trace to the browser. */
function plainErrors(log: Logger) {
  return (err: unknown, _req: Request, res: Response, _next: NextFunction): void => {
    const { status: raw, statusCode } = (err ?? {}) as { status?: unknown; statusCode?: unknown };
    const status = Number(raw ?? statusCode) || 500;
    if (status >= 500)
      log.error('Request failed', { requestId: requestIdOf(res), ...errorFields(err) });
    if (res.headersSent) return;
    let message = 'Something went wrong on the server. The details are in the server log.';
    if (status === 404) message = 'Not found.';
    else if (status < 500) message = 'Bad request.';
    res.status(status).type('text/plain').send(message);
  };
}

export function createApp(options: AppOptions): express.Express {
  const { config, services, log } = options;
  const { db, identity } = services;
  const app = express();
  app.disable('x-powered-by');
  // how many proxies in front may say who the client is (X-Forwarded-For) and how it connected
  app.set('trust proxy', config.trustProxy);
  const gate = new Gate({
    core: identity,
    baseUrl: config.baseUrl,
    // the demo's visitor is the first sample person until they choose another (D9)
    visitor: identity.settings.demo ? () => db.users.firstSample() : undefined,
  });
  app.use(requestLog(log));
  app.use(securityHeaders(config));
  app.use(hostCheck(config));
  // engine work knows whose it is, and stops when nobody waits for it
  app.use(requestContext((req, res) => personKey(identity.settings.demo, gate, req, res)));
  app.use(probes({ db, engine: services.engine, draining: options.draining ?? (() => false) }));
  app.use(
    '/api',
    noStore,
    apiRouter({
      wf: services.wf,
      webhooks: services.webhooks,
      identity,
      gate,
      version: SERVER_VERSION,
      log,
      maxUploadBytes: config.maxUploadBytes,
      examplesDir: options.examplesDir ?? path.resolve('examples'),
      checkResponses: options.checkResponses ?? false,
      onRoute: options.onRoute,
    }),
  );
  if (existsSync(config.webDir)) {
    const dist = config.webDir;
    app.use(express.static(dist, { index: false, maxAge: STATIC_MAX_AGE }));
    // `root` applies the dotfile rule to the requested path only, so a checkout under ~/.work/ is still served
    app.get(/^(?!\/api).*/, (_req, res, next) => {
      res.sendFile('index.html', { root: dist }, (err) => {
        if (err) next(err);
      });
    });
  }
  app.use(plainErrors(log));
  return app;
}
