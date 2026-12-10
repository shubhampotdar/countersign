// @vitest-environment jsdom
/**
 * An attempt ends only when the server has answered it: done, not made, or refused in its own
 * words. A session that ends mid-save, or a page that goes away, keeps the attempt and its key, so
 * the next save of the same edits asks the server about it rather than saving them twice.
 */
import { act, renderHook } from '@testing-library/react';
import { beforeEach, expect, it, vi } from 'vitest';
import { ApiError, SAVED_OUT_OF_REACH } from '../../src/web/api/client';
import { keepFor } from '../../src/web/kept';
import { useSaveAttempt } from '../../src/web/pages/editor/save-attempt';
import { freshTab } from './storage-modes';

beforeEach(() => {
  freshTab();
  keepFor('priya');
  let n = 0;
  vi.spyOn(crypto, 'randomUUID').mockImplementation(() => {
    n += 1;
    return `key-${n}-0000-0000-0000-000000000000`;
  });
});

const SENT = { typed: { Inputs: { '1:1': '4242' } } };

it.each([
  ['the session ended', new ApiError('Signed out.', 'signed-out', 401)],
  ['the page went away', new ApiError('Cancelled.', 'cancelled', 0)],
])('keeps the key when %s, so the same save is not made twice', (_when, error) => {
  const { result } = renderHook(() => useSaveAttempt(5, () => undefined));
  let first = '';
  act(() => {
    first = result.current.begin(9, SENT);
  });
  act(() => {
    result.current.failed(error);
  });
  let again = '';
  act(() => {
    again = result.current.begin(9, SENT);
  });
  expect(again).toBe(first);
});

it('ends the attempt on the server’s own refusal: the next save is a new one', () => {
  const { result } = renderHook(() => useSaveAttempt(5, () => undefined));
  let first = '';
  act(() => {
    first = result.current.begin(9, SENT);
  });
  act(() => {
    result.current.failed(new ApiError('This draft is closed.', 'refused', 409));
  });
  let again = '';
  act(() => {
    again = result.current.begin(9, SENT);
  });
  expect(again).not.toBe(first);
});

it('ends the attempt when it was made where the person can no longer open it, saying so', () => {
  const { result } = renderHook(() => useSaveAttempt(5, () => undefined));
  let first = '';
  act(() => {
    first = result.current.begin(9, SENT);
  });
  act(() => {
    result.current.failed(new ApiError(SAVED_OUT_OF_REACH, 'out-of-reach', 201));
  });
  expect(result.current.outcome).toEqual({ state: 'out-of-reach', words: SAVED_OUT_OF_REACH });
  let again = '';
  act(() => {
    again = result.current.begin(9, SENT);
  });
  expect(again).not.toBe(first);
});
