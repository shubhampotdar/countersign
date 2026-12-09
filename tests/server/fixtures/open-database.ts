/**
 * Opens the database named on the command line at the moment given, as a
 * server starting beside another would, and prints OK or the message it got.
 * Run by migrations.test.ts in several processes at once.
 */
import { Db } from '../../../src/server/db';

const [file, at] = process.argv.slice(2);
while (Date.now() < Number(at)) {
  // wait, so every process opens at the same moment
}
try {
  Db.open(file).close();
  console.log('OK');
} catch (e) {
  console.log(`FAILED: ${e instanceof Error ? e.message : String(e)}`);
}
