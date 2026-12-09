/**
 * Walks the request schemas of the contract and says where one could let an
 * unbounded value through (a number, string or array without a limit) or an
 * object that accepts keys it does not declare. Used by request-limits.test.ts
 * and by the access checks in identity.test.ts.
 */
import type { z } from 'zod';
import * as api from '../../src/shared/api';
import type { EndpointSpec } from '../../src/shared/api/endpoint';

interface Def {
  type: string;
  [key: string]: unknown;
}
type Schema = { def: Def };
interface CheckDef {
  check: string;
  format?: string;
  pattern?: RegExp;
}

function isEndpoint(value: unknown): value is EndpointSpec {
  return (
    typeof value === 'object' &&
    value !== null &&
    'method' in value &&
    'path' in value &&
    'access' in value
  );
}

/** Every endpoint in the contract, mounted or not, with the group it is in (`members`, `tokens`, ...). */
export function allEndpoints(): Array<EndpointSpec & { group: string }> {
  const found: Array<EndpointSpec & { group: string }> = [];
  for (const [group, members] of Object.entries(api))
    if (typeof members === 'object' && members !== null)
      for (const value of Object.values(members))
        if (isEndpoint(value)) found.push({ ...value, group });
  return found;
}

function checksOf(def: Def): CheckDef[] {
  const checks = (def.checks ?? []) as Array<{ _zod: { def: CheckDef } }>;
  // oxlint-disable-next-line no-underscore-dangle -- zod keeps a check's definition only here
  return checks.map((c) => c._zod.def);
}

/** A regex limits the length when it is anchored and repeats nothing without a bound. */
function boundedPattern(pattern: RegExp): boolean {
  const source = pattern.source.replace(/\\./g, '');
  return source.startsWith('^') && source.endsWith('$') && !/[+*]|\{\d+,\}/.test(source);
}

/** Paths in `schema` that are unbounded or not strict; `strict` whether objects must refuse unknown keys. */
export function looseParts(schema: unknown, at: string, strict: boolean): string[] {
  const { def } = schema as Schema;
  const inner = (s: unknown): string[] => looseParts(s, at, strict);
  switch (def.type) {
    case 'object': {
      const shape = def.shape as Record<string, unknown>;
      const catchall = (def.catchall as Schema | undefined)?.def.type;
      const own = strict && catchall !== 'never' ? [`${at || '(body)'}: accepts unknown keys`] : [];
      return [
        ...own,
        ...Object.entries(shape).flatMap(([key, s]) =>
          looseParts(s, at ? `${at}.${key}` : key, strict),
        ),
      ];
    }
    case 'string': {
      const checks = checksOf(def);
      const bounded = checks.some(
        (c) =>
          c.check === 'max_length' ||
          c.check === 'length_equals' ||
          (c.check === 'string_format' &&
            (c.format !== 'regex' || (c.pattern && boundedPattern(c.pattern)))),
      );
      return bounded ? [] : [`${at}: string without a maximum length`];
    }
    case 'number': {
      const checks = checksOf(def).map((c) => c.check);
      return checks.includes('less_than') && checks.includes('greater_than')
        ? []
        : [`${at}: number without both a minimum and a maximum`];
    }
    case 'array': {
      const own = checksOf(def).some((c) => c.check === 'max_length' || c.check === 'length_equals')
        ? []
        : [`${at}: array without a maximum length`];
      return [...own, ...looseParts(def.element, `${at}[]`, strict)];
    }
    case 'record':
      return [
        ...looseParts(def.keyType, `${at}{key}`, strict),
        ...looseParts(def.valueType, `${at}{}`, strict),
      ];
    case 'optional':
    case 'nullable':
    case 'default':
    case 'prefault':
    case 'readonly':
    case 'nonoptional':
    case 'catch':
      return inner(def.innerType);
    case 'pipe': {
      // bounded when either end is: a string read as a number is limited by the number
      const a = inner(def.in);
      const b = inner(def.out);
      return a.length === 0 || b.length === 0 ? [] : [...a, ...b];
    }
    case 'union':
      return (def.options as unknown[]).flatMap(inner);
    case 'lazy':
      return inner((def.getter as () => unknown)());
    case 'enum':
    case 'literal':
    case 'boolean':
    case 'null':
    case 'undefined':
    case 'transform':
      return [];
    default:
      return [`${at}: ${def.type} (not understood by the check)`];
  }
}

export type AnySchema = z.ZodType;

/** The schema a value ends up checked by: through optional, default, and a pipe's far end. */
function settled(schema: unknown): unknown {
  const { def } = schema as Schema;
  if (def.type === 'pipe') return settled(def.out);
  if ('innerType' in def) return settled(def.innerType);
  return schema;
}

/** Every field of every object in `schema`, as [path, key, the schema its value ends up checked by]. */
export function fieldsOf(schema: unknown, at: string): Array<[string, string, unknown]> {
  const { def } = settled(schema) as Schema;
  switch (def.type) {
    case 'object':
      return Object.entries(def.shape as Record<string, unknown>).flatMap(([key, s]) => {
        const path = at ? `${at}.${key}` : key;
        return [[path, key, settled(s)] as [string, string, unknown], ...fieldsOf(s, path)];
      });
    case 'array':
      return fieldsOf(def.element, `${at}[]`);
    case 'union':
      return (def.options as unknown[]).flatMap((s) => fieldsOf(s, at));
    default:
      return [];
  }
}
