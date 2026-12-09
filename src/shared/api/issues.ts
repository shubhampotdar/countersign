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

function describe(issue: z.core.$ZodIssue): string {
  switch (issue.code) {
    case 'invalid_type':
      return isMissing(issue)
        ? 'is required'
        : `must be ${TYPE_WORDS[issue.expected] ?? issue.expected}`;
    case 'invalid_value':
      return `must be one of: ${issue.values.map(String).join(', ')}`;
    case 'invalid_union':
      return 'is not one of the accepted forms';
    default:
      // messages written in the schemas, and zod's for sizes and formats, are already plain
      return issue.message;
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
