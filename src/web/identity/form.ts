/**
 * Forms checked with the contract's own schemas (D27): the same rules the server applies, so a
 * mistake is named beside its field before anything is sent. What the server still refuses comes
 * back the same way, as `fields`, or as one failure for the whole form.
 */
import { useState, type FormEvent } from 'react';
import type { z } from 'zod';
import { type ApiError, request, toApiError } from '../api/client';

/** What is wrong with each field, by its name, as a sentence. */
export type FieldErrors = Partial<Record<string, string>>;

/** "must be at least 10 characters" → "Must be at least 10 characters." */
export function sentence(message: string): string {
  const text = message.trim();
  const capitalised = text.charAt(0).toUpperCase() + text.slice(1);
  return /[.!?]$/.test(capitalised) ? capitalised : `${capitalised}.`;
}

function addError(errors: FieldErrors, path: string, message: string): void {
  // the first complaint about a field is the one to fix first
  errors[path] ??= sentence(message);
}

/** The schema's complaints about a form, by field. */
export function schemaErrors(error: z.ZodError): FieldErrors {
  const errors: FieldErrors = {};
  for (const issue of error.issues) addError(errors, issue.path.join('.'), issue.message);
  return errors;
}

/** The server's complaints about a request's fields (`fields` of its error body), by field. */
export function serverFieldErrors(error: ApiError): FieldErrors {
  const errors: FieldErrors = {};
  const { body } = error;
  if (typeof body !== 'object' || body === null || !('fields' in body)) return errors;
  const { fields } = body;
  if (!Array.isArray(fields)) return errors;
  for (const field of fields as unknown[]) {
    if (typeof field !== 'object' || field === null) continue;
    if (!('path' in field) || !('message' in field)) continue;
    const { path, message } = field;
    if (typeof path === 'string' && typeof message === 'string') addError(errors, path, message);
  }
  return errors;
}

export interface FormState {
  errors: FieldErrors;
  /** a failure that is not about one field: a wrong password, the server unreachable */
  failure: ApiError | null;
  busy: boolean;
  /** check `values`, then send them */
  submit: () => void;
  /** the same, as the handler of a form's submit event */
  onSubmit: (e: FormEvent<HTMLFormElement>) => void;
}

/**
 * A form whose `values` must pass `schema` before `send` is called with what the schema made of
 * them (trimmed, lower-cased). After a failed attempt the focus goes to the first field to fix.
 */
export function useCheckedForm<S extends z.ZodType>(
  schema: S,
  values: z.input<S>,
  send: (body: z.output<S>) => Promise<void>,
): FormState {
  const [errors, setErrors] = useState<FieldErrors>({});
  const [failure, setFailure] = useState<ApiError | null>(null);
  const [busy, setBusy] = useState(false);
  const showErrors = (found: FieldErrors): void => {
    setErrors(found);
    // once they are drawn, go to the first field to fix; one form is open at a time, so the
    // first field marked wrong on the page is this form's
    requestAnimationFrame(() => {
      document.querySelector<HTMLElement>('[aria-invalid="true"]')?.focus();
    });
  };

  const check = async (): Promise<void> => {
    const checked = schema.safeParse(values);
    if (!checked.success) {
      showErrors(schemaErrors(checked.error));
      setFailure(null);
      return;
    }
    setErrors({});
    setFailure(null);
    setBusy(true);
    try {
      await send(checked.data);
    } catch (e) {
      const error = toApiError(e);
      const fieldErrors = serverFieldErrors(error);
      if (Object.keys(fieldErrors).length > 0) showErrors(fieldErrors);
      else setFailure(error);
    } finally {
      setBusy(false);
    }
  };
  return {
    errors,
    failure,
    busy,
    submit: () => void check(),
    onSubmit: (e) => {
      e.preventDefault();
      void check();
    },
  };
}

/** Send a checked body to `path` with POST and return the JSON answer. */
export function post<T>(path: string, body: unknown): Promise<T> {
  return request<T>(path, { method: 'POST', body });
}
