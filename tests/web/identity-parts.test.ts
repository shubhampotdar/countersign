// @vitest-environment jsdom
/** The pieces under the identity pages: the client's view of failures, form errors, safe paths. */
import { describe, expect, it, vi } from 'vitest';
import { ApiError, onSignedOut, request } from '../../src/web/api/client';
import { z } from 'zod';
import { schemaErrors, sentence, serverFieldErrors } from '../../src/web/identity/form';
import { nextPath, signInFor, tokenFrom } from '../../src/web/identity/next';
import { failing, fakeApi } from './fake-api';

describe('the API client', () => {
  it('tells listeners of every 401, keeping the server’s words and request id', async () => {
    fakeApi({ '/drafts/1': failing(401, 'Your session has ended.') });
    const heard = vi.fn();
    const stop = onSignedOut(heard);
    const error = await request('/drafts/1').catch((e: unknown) => e);
    stop();
    expect(error).toBeInstanceOf(ApiError);
    expect(heard).toHaveBeenCalledWith(error);
    expect(error).toMatchObject({
      reason: 'signed-out',
      message: 'Your session has ended.',
      requestId: 'req-test-1',
    });
  });

  it('takes the request id from the header when the body is not JSON', async () => {
    fakeApi({
      '/files/1': () =>
        new Response('<html>Bad gateway</html>', {
          status: 502,
          headers: { 'x-request-id': 'from-header' },
        }),
    });
    const error = await request('/files/1').catch((e: unknown) => e);
    expect(error).toMatchObject({ reason: 'unreadable', status: 502, requestId: 'from-header' });
  });
});

describe('form errors', () => {
  it('reads as sentences', () => {
    expect(sentence('must be at least 10 characters')).toBe('Must be at least 10 characters.');
    expect(sentence('Already a sentence.')).toBe('Already a sentence.');
  });

  it('found before sending read the same as the server’s, not in zod’s words', () => {
    const Body = z.strictObject({ name: z.string().max(3), tags: z.array(z.string()).max(1) });
    const checked = Body.safeParse({ name: 'Grace', tags: ['a', 'b'] });
    if (checked.success) throw new Error('the body should not pass');
    expect(schemaErrors(checked.error)).toEqual({
      name: 'Must be at most 3 characters.',
      tags: 'Must have at most 1 item.',
    });
  });

  it('come from the server’s fields, ignoring anything malformed', () => {
    const error = new ApiError('Check the form.', 'refused', 400, {
      fields: [
        { path: 'email', message: 'must be an email address' },
        { path: 'email', message: 'a second complaint' },
        { path: 'name' },
        'nonsense',
      ],
    });
    expect(serverFieldErrors(error)).toEqual({ email: 'Must be an email address.' });
  });
});

describe('where to go after signing in', () => {
  it('stays on this site', () => {
    expect(nextPath('?next=%2Fw%2F2')).toBe('/w/2');
    expect(nextPath('?next=//evil.example')).toBe('/');
    expect(nextPath('?next=/%5Cevil.example')).toBe('/');
    expect(nextPath('?next=https://evil.example')).toBe('/');
    expect(nextPath('')).toBe('/');
  });

  it('comes back to the page that asked', () => {
    expect(signInFor('/')).toBe('/sign-in');
    expect(signInFor('/cr/3?x=1')).toBe('/sign-in?next=%2Fcr%2F3%3Fx%3D1');
  });

  it('reads a link’s token after “#”, even when the link is cut short', () => {
    expect(tokenFrom('#abc%2Fdef')).toBe('abc/def');
    expect(tokenFrom('#abc%')).toBe('abc%');
    expect(tokenFrom('')).toBe('');
  });
});
