/**
 * One exact text for a JSON value, so that a signature or a MAC computed over
 * it can be checked by anyone who has the value, whatever order its keys were
 * written in. This is the JSON Canonicalization Scheme (RFC 8785): object keys
 * sorted by UTF-16 code units, no whitespace, strings and numbers written as
 * JSON.stringify writes them.
 *
 * Only JSON data is accepted: plain objects, arrays, strings, finite numbers,
 * booleans and null. An object property whose value is undefined is left out,
 * as JSON.stringify leaves it out. Anything else is refused rather than
 * converted, so what is signed is always exactly what was meant.
 */

/** A string with a UTF-16 surrogate that is not part of a pair, which JSON cannot carry faithfully. */
const LONE_SURROGATE = /\p{Cs}/u;

function isPlainObject(value: object): value is Record<string, unknown> {
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function write(value: unknown, path: string): string {
  if (value === null || typeof value === 'boolean') return String(value);
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new TypeError(`${path} is not a finite number.`);
    return JSON.stringify(value);
  }
  if (typeof value === 'string') {
    if (LONE_SURROGATE.test(value)) throw new TypeError(`${path} has an unpaired surrogate.`);
    return JSON.stringify(value);
  }
  if (Array.isArray(value))
    return `[${value.map((item, i) => write(item, `${path}[${i}]`)).join(',')}]`;
  if (typeof value === 'object' && isPlainObject(value)) {
    const keys = Object.keys(value).filter((key) => value[key] !== undefined);
    keys.sort();
    const members = keys.map((key) => `${write(key, path)}:${write(value[key], `${path}.${key}`)}`);
    return `{${members.join(',')}}`;
  }
  throw new TypeError(`${path} is not JSON data.`);
}

/** The canonical JSON text of a value; throws a TypeError naming the first part that is not JSON data. */
export function canonicalJson(value: unknown): string {
  return write(value, 'value');
}
