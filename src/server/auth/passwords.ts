/**
 * Password hashing with scrypt from node:crypto (D4): N = 2^17, r = 8, p = 1,
 * a random salt per password, and the parameters kept with each hash so they
 * can be raised later; a hash made with weaker ones is replaced at the next
 * sign-in. Each hash takes about 128 MB and a few hundred milliseconds, off
 * the event loop, so at most two run at once and the rest wait their turn.
 */
import { randomBytes, scrypt, timingSafeEqual } from 'node:crypto';

export interface ScryptCost {
  /** CPU and memory cost, a power of two */
  N: number;
  r: number;
  p: number;
}

/** The cost of every new hash. */
export const PASSWORD_COST: ScryptCost = { N: 2 ** 17, r: 8, p: 1 };

const SALT_BYTES = 16;
const KEY_BYTES = 32;
const PARALLEL = 2;
const FORMAT = /^scrypt\$(\d+)\$(\d+)\$(\d+)\$([\w+/=-]+)\$([\w+/=-]+)$/;

function derive(password: string, salt: Buffer, cost: ScryptCost): Promise<Buffer> {
  // scrypt needs 128 * N * r bytes; Node refuses more than 32 MB unless told
  const maxmem = 2 * 128 * cost.N * cost.r;
  return new Promise((resolve, reject) =>
    scrypt(password, salt, KEY_BYTES, { ...cost, maxmem }, (error, key) =>
      error ? reject(error) : resolve(key),
    ),
  );
}

function parse(stored: string): { cost: ScryptCost; salt: Buffer; key: Buffer } | null {
  const match = FORMAT.exec(stored);
  if (!match) return null;
  const [, N, r, p, salt, key] = match;
  return {
    cost: { N: Number(N), r: Number(r), p: Number(p) },
    salt: Buffer.from(salt, 'base64'),
    key: Buffer.from(key, 'base64'),
  };
}

export class Passwords {
  private running = 0;
  private readonly waiting: Array<() => void> = [];
  /** compared against when there is no account, so a wrong address takes as long as a wrong password */
  private decoy: Promise<string> | undefined;
  /** how many keys this has derived, for tests that check a sign-in does the same work either way */
  derivations = 0;

  /** `cost` is lowered only by tests; the server always uses PASSWORD_COST. */
  constructor(private readonly cost: ScryptCost = PASSWORD_COST) {}

  async hash(password: string): Promise<string> {
    const salt = randomBytes(SALT_BYTES);
    const key = await this.limited(() => derive(password, salt, this.cost));
    const { N, r, p } = this.cost;
    return `scrypt$${N}$${r}$${p}$${salt.toString('base64')}$${key.toString('base64')}`;
  }

  /** Whether `password` matches `stored`; null (no password) never matches but takes as long. */
  async verify(password: string, stored: string | null): Promise<boolean> {
    const parsed = parse(stored ?? (await (this.decoy ??= this.hash(newDecoy()))));
    if (!parsed) return false;
    const key = await this.limited(() => derive(password, parsed.salt, parsed.cost));
    return stored !== null && key.length === parsed.key.length && timingSafeEqual(key, parsed.key);
  }

  /** The hash was made with weaker parameters than new hashes get. */
  isOutdated(stored: string): boolean {
    const parsed = parse(stored);
    if (!parsed) return true;
    const { N, r, p } = parsed.cost;
    return N < this.cost.N || r < this.cost.r || p < this.cost.p;
  }

  private async limited<T>(work: () => Promise<T>): Promise<T> {
    if (this.running >= PARALLEL) await new Promise<void>((resolve) => this.waiting.push(resolve));
    this.running++;
    this.derivations++;
    try {
      return await work();
    } finally {
      this.running--;
      this.waiting.shift()?.();
    }
  }
}

function newDecoy(): string {
  return randomBytes(SALT_BYTES).toString('base64');
}
