/**
 * Files the browser saves: downloads are fetched by the app and handed to the browser, so a flow
 * reads what was saved from a folder of its own, not from a link's address.
 */
import { mkdtempSync, readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import type { Page } from 'puppeteer-core';
import { DATA, sleep } from './harness';

const WAIT_STEP_MS = 200;
const WAIT_MOST_MS = 15000;

export interface Saved {
  name: string;
  bytes: Buffer;
}

export class Downloads {
  private constructor(private readonly dir: string) {}

  /** Saves what `page` downloads into a new folder of its own. */
  static async catchOn(page: Page): Promise<Downloads> {
    const dir = mkdtempSync(path.join(DATA, 'downloads-'));
    const session = await page.createCDPSession();
    await session.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: dir });
    return new Downloads(dir);
  }

  /** The files saved so far, finished ones only. */
  names(): string[] {
    return readdirSync(this.dir).filter((name) => !name.endsWith('.crdownload'));
  }

  /** The next file saved after `before` names, once it is complete. */
  async next(before: string[]): Promise<Saved> {
    for (let waited = 0; waited < WAIT_MOST_MS; waited += WAIT_STEP_MS) {
      const name = this.names().find((n) => !before.includes(n));
      if (name) return { name, bytes: readFileSync(path.join(this.dir, name)) };
      await sleep(WAIT_STEP_MS);
    }
    throw new Error('no file was saved');
  }

  /** True when nothing new is saved within `ms`. */
  async nothingAfter(before: string[], ms: number): Promise<boolean> {
    await sleep(ms);
    return this.names().every((n) => before.includes(n));
  }
}
