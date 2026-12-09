/** Start the server (`npm run server`, `countersign serve`); src/server/serve.ts does the work. */
import { createLogger } from './log';
import { serve, StartupError } from './serve';

serve().then(
  (code) => process.exit(code),
  (e: unknown) => {
    if (!(e instanceof StartupError)) throw e;
    // the settings may not be read yet, so this line goes out whatever the log level
    createLogger('error').error(e.message);
    process.exit(1);
  },
);
