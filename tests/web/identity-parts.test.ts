// @vitest-environment jsdom
/** The pieces under the identity pages: the client's view of failures, form errors, safe paths. */
import { describe, expect, it, vi } from 'vitest';
import { ApiError, onSignedOut, request, setRequestHeader } from '../../src/web/api/client';
import { sentence, serverFieldErrors } from '../../src/web/identity/form';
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

  it('sends the headers it is given, until told to stop', async () => {
    const sent: (string | null)[] = [];
    vi.stubGlobal(
      'fetch',
      vi.fn(async (_input: RequestInfo | URL, init?: RequestInit) => {
        sent.push(new Headers(init?.headers).get('x-user-id'));
        return Response.json({});
      }),
    );
    setRequestHeader('x-user-id', 'marcus');
    await request('/bootstrap');
    setRequestHeader('x-user-id', null);
    await request('/bootstrap');
    expect(sent).toEqual(['marcus', null]);
  });
});

describe('form errors', () => {
  it('reads as sentences', () => {
    expect(sentence('must be at least 10 characters')).toBe('Must be at least 10 characters.');
    expect(sentence('Already a sentence.')).toBe('Already a sentence.');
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
