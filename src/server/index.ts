/**
 * Start the server: read the settings (docs/configuration.md), open the
 * database and the file store, and listen. A setting with a bad value, or a
 * database newer than this server, stops it with a message saying why.
 */
import { APP_NAME } from '../shared/glossary';
import { createApp } from './app';
import { type Config, ConfigError, loadConfig, unknownSettings } from './config';
import { DatabaseVersionError } from './db/migrate';
import { createLogger, errorFields } from './log';
import { openServices, type Services } from './services';

function fail(message: string): never {
  // the settings are not read yet, so this line goes out whatever the log level
  createLogger('error').error(message);
  process.exit(1);
}

let config: Config;
try {
  config = loadConfig();
} catch (e) {
  if (e instanceof ConfigError) fail(e.message);
  throw e;
}
const log = createLogger(config.logLevel);
for (const name of unknownSettings())
  log.warn('Ignoring an environment variable that is not a setting', { variable: name });

let services: Services;
try {
  services = openServices(config, log);
} catch (e) {
  if (e instanceof DatabaseVersionError) fail(e.message);
  throw e;
}
const { wf, db } = services;
const app = createApp({ config, services, log });

function listening(): void {
  log.info(`${APP_NAME} is running`, { url: `http://localhost:${config.port}` });
  // prepare open change requests in the background so first views of large workbooks are quick
  const started = Date.now();
  wf.warmUp()
    .then(() => log.info('Open change requests prepared', { durationMs: Date.now() - started }))
    .catch((e: unknown) => log.error('Preparing open change requests failed', errorFields(e)));
}
// without a host, every interface
const server = config.host
  ? app.listen(config.port, config.host, listening)
  : app.listen(config.port, listening);

/** Finish the requests in flight, then close the database. */
function shutDown(signal: string): void {
  log.info('Shutting down', { signal });
  server.close(() => {
    db.close();
    process.exit(0);
  });
}
process.once('SIGTERM', () => shutDown('SIGTERM'));
process.once('SIGINT', () => shutDown('SIGINT'));
