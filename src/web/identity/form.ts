/**
 * Forms checked with the contract's own schemas (D27): the same rules the server applies, so a
 * mistake is named beside its field before anything is sent. What the server still refuses comes
 * back the same way, as `fields`, or as one failure for the whole form.
 */
import { useRef, useState, type FormEvent } from 'react';
import type { z } from 'zod';
import { fieldIssues } from '../../shared/api/issues';
import { focusIfLost } from '../components/focus-landing';
import { type ApiError, toApiError } from '../api/client';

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

/** The schema's complaints about a form, by field, in the words the server would use. */
export function schemaErrors(error: z.ZodError): FieldErrors {
  const errors: FieldErrors = {};
  for (const { path, message } of fieldIssues(error)) addError(errors, path, message);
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
  /** whether the last send did not go through; false before any */
  failed: boolean;
  /** check `values`, then send them; `form` is the form element, where focus goes to a mistake */
  submit: (form?: HTMLFormElement) => void;
  /** the same, as the handler of a form's submit event */
  onSubmit: (e: FormEvent<HTMLFormElement>) => void;
}

/**
 * A form whose `values` must pass `schema` before `send` is called with what the schema made of
 * them (trimmed, lower-cased). After a failed attempt the focus goes to the first field to fix in
 * this form. A server complaint about a field the form does not show (a link's token) is shown as
 * the failure of the whole form, so it is never lost.
 */
export function useCheckedForm<S extends z.ZodType>(
  schema: S,
  values: z.input<S>,
  send: (body: z.output<S>) => Promise<void>,
): FormState {
  const [errors, setErrors] = useState<FieldErrors>({});
  const [failure, setFailure] = useState<ApiError | null>(null);
  const [busy, setBusy] = useState(false);
  const [failed, setFailed] = useState(false);
  const formElement = useRef<HTMLFormElement | null>(null);
  /** `whole`: the server's failure, shown as well if a field it names has no box here */
  const showErrors = (found: FieldErrors, whole: ApiError | null = null): void => {
    setErrors(found);
    // once they are drawn, go to the first field to fix
    requestAnimationFrame(() => {
      const marked = formElement.current?.querySelectorAll<HTMLElement>('[aria-invalid="true"]');
      marked?.[0]?.focus();
      if (whole && (marked?.length ?? 0) < Object.keys(found).length) setFailure(whole);
    });
  };

  const check = async (form: HTMLFormElement | undefined): Promise<void> => {
    formElement.current = form ?? null;
    const checked = schema.safeParse(values);
    if (!checked.success) {
      showErrors(schemaErrors(checked.error));
      setFailure(null);
      return;
    }
    setErrors({});
    setFailure(null);
    const startedFrom = document.activeElement;
    setBusy(true);
    setFailed(false);
    try {
      await send(checked.data);
    } catch (e) {
      setFailed(true);
      const error = toApiError(e);
      const fieldErrors = serverFieldErrors(error);
      if (Object.keys(fieldErrors).length > 0) showErrors(fieldErrors, error);
      else setFailure(error);
    } finally {
      setBusy(false);
      // back on the submit button if the page took the focus meanwhile, to try again
      // (a field to fix takes it first, above)
      requestAnimationFrame(() => focusIfLost(startedFrom));
    }
  };
  return {
    errors,
    failure,
    busy,
    failed,
    submit: (form) => void check(form),
    onSubmit: (e) => {
      e.preventDefault();
      void check(e.currentTarget);
    },
  };
}
