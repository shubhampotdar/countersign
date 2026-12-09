/**
 * Plain words for what was wrong with a request, from a schema's issues.
 * The server sends these in an error's `fields`; a form can show the same
 * words next to its inputs.
 */
import type { z } from 'zod';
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

/** One entry per issue, with the dotted path of the field (`reviewers.0`); one per field a request does not take. */
export function fieldIssues(error: z.ZodError): FieldIssue[] {
  return error.issues.flatMap((issue) => {
    const at = issue.path.map(String);
    if (issue.code === 'unrecognized_keys')
      return issue.keys.map((key) => ({
        path: [...at, key].join('.'),
        message: 'is not a field of this request',
      }));
    return [{ path: at.join('.'), message: describe(issue) }];
  });
}

/** One sentence for a person: the first problem, naming its field. */
export function issueSummary(fields: FieldIssue[]): string {
  const [first] = fields;
  if (!first) return 'The request is not valid.';
  const field = first.path ? `${first.path} ` : 'The request ';
  const more =
    fields.length > 1
      ? ` (and ${fields.length - 1} more problem${fields.length > 2 ? 's' : ''})`
      : '';
  return `${field}${first.message}${more}.`;
}
