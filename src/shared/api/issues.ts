/**
 * Plain words for what was wrong with a request, from a schema's issues.
 * The server sends these in an error's `fields`; a form can show the same
 * words next to its inputs.
 */
import type { z } from 'zod';
import { FIELD_PATH_SHOWN, FIELDS_SHOWN } from './bounds';
import type { FieldIssue } from './common';

const TYPE_WORDS: Record<string, string> = {
  string: 'text',
  number: 'a number',
  int: 'a whole number',
  boolean: 'true or false',
  array: 'a list',
  object: 'an object',
};

/**
 * Whether the value was missing. Issues carry the input only when parsed with
 * `reportInput`; otherwise zod's own message says what it received.
 */
function isMissing(issue: z.core.$ZodIssueInvalidType): boolean {
  if ('input' in issue) return issue.input === undefined;
  return issue.message.endsWith('received undefined');
}

/** What a size is counted in: the characters of text, the items of a list. */
const UNITS: Record<string, [one: string, many: string]> = {
  string: ['character', 'characters'],
  array: ['item', 'items'],
  set: ['item', 'items'],
  file: ['byte', 'bytes'],
};

const count = (n: number | bigint): string => Number(n).toLocaleString('en-US');

/** "must be at most 80 characters", "must be more than 0", "must have at least 1 item" */
function sizeWords(
  origin: string,
  bound: number | bigint,
  inclusive: boolean | undefined,
  side: 'most' | 'least',
): string {
  const unit = UNITS[origin];
  if (!unit) {
    if (inclusive === false)
      return `must be ${side === 'most' ? 'less' : 'more'} than ${count(bound)}`;
    return `must be at ${side} ${count(bound)}`;
  }
  if (origin === 'string' && side === 'least' && Number(bound) === 1) return 'must not be empty';
  const n = Number(bound) + (inclusive === false ? (side === 'most' ? -1 : 1) : 0);
  const verb = origin === 'string' ? 'be' : 'have';
  return `must ${verb} at ${side} ${count(n)} ${n === 1 ? unit[0] : unit[1]}`;
}

/** Formats a string can be checked against, in words. */
const FORMAT_WORDS: Record<string, string> = {
  datetime: 'must be a date and time, such as 2026-12-31T17:00:00Z',
  date: 'must be a date, such as 2026-12-31',
  email: 'must be an email address',
  url: 'must be a web address',
  regex: 'is not in the expected form',
};

/**
 * zod's own wording ("Too big: expected array to have <=10000 items") is for
 * programmers; a message written in a schema (`{ error }`) is already ours.
 */
const ZOD_WORDING = /^(Too big|Too small|Invalid|Expected|Unrecognized)\b/;

function describe(issue: z.core.$ZodIssue): string {
  if (!ZOD_WORDING.test(issue.message) && issue.code !== 'invalid_type') return issue.message;
  switch (issue.code) {
    case 'invalid_type':
      return isMissing(issue)
        ? 'is required'
        : `must be ${TYPE_WORDS[issue.expected] ?? issue.expected}`;
    case 'invalid_value':
      return `must be one of: ${issue.values.map(String).join(', ')}`;
    case 'invalid_union':
      return 'is not one of the accepted forms';
    case 'too_big':
      return sizeWords(issue.origin, issue.maximum, issue.inclusive, 'most');
    case 'too_small':
      return sizeWords(issue.origin, issue.minimum, issue.inclusive, 'least');
    case 'invalid_format':
      return FORMAT_WORDS[issue.format] ?? 'is not in the expected form';
    case 'not_multiple_of':
      return `must be a multiple of ${count(issue.divisor)}`;
    case 'invalid_key':
      return 'has a key that is not accepted';
    case 'invalid_element':
      return 'has a value that is not accepted';
    default:
      return 'is not valid';
  }
}

/** A field's path as a refusal shows it: a key nobody declared may be megabytes long. */
function shownPath(path: string): string {
  if (path.length <= FIELD_PATH_SHOWN) return path;
  const points = Array.from(path.slice(0, FIELD_PATH_SHOWN * 2 + 1));
  if (points.length <= FIELD_PATH_SHOWN) return path;
  return `${points.slice(0, FIELD_PATH_SHOWN - 1).join('')}…`;
}

/**
 * One entry per issue, with the dotted path of the field (`reviewers.0`, clipped to
 * FIELD_PATH_SHOWN characters); one per field a request does not take. The first `most`
 * of them (FIELDS_SHOWN): `issueCount` says how many there are in all.
 */
export function fieldIssues(error: z.ZodError, most = FIELDS_SHOWN): FieldIssue[] {
  const fields: FieldIssue[] = [];
  for (const issue of error.issues) {
    const at = issue.path.map(String);
    if (issue.code === 'unrecognized_keys') {
      for (const key of issue.keys.slice(0, most - fields.length))
        fields.push({
          path: shownPath([...at, key].join('.')),
          message: 'is not a field of this request',
        });
    } else fields.push({ path: shownPath(at.join('.')), message: describe(issue) });
    if (fields.length >= most) break;
  }
  return fields;
}

/** How many entries `fieldIssues` would make of every issue. */
export function issueCount(error: z.ZodError): number {
  let total = 0;
  for (const issue of error.issues)
    total += issue.code === 'unrecognized_keys' ? issue.keys.length : 1;
  return total;
}

/** One sentence for a person: the first problem, naming its field, and how many more there are. */
export function issueSummary(fields: FieldIssue[], total = fields.length): string {
  const [first] = fields;
  if (!first) return 'The request is not valid.';
  const field = first.path ? `${first.path} ` : 'The request ';
  const more = total > 1 ? ` (and ${total - 1} more problem${total > 2 ? 's' : ''})` : '';
  return `${field}${first.message}${more}.`;
}
