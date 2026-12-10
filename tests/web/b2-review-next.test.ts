// Probe 1: can ?next= name another site and still pass nextPath()?
import { describe, expect, it } from 'vitest';
import { nextPath } from '../../src/web/identity/next';

const ORIGIN = 'https://countersign.example';
const leavesSite = (path: string): boolean => new URL(path, ORIGIN).origin !== ORIGIN;

const tries = [
  '?next=/%09/evil.invalid/x',
  '?next=/%0A/evil.invalid',
  '?next=/%0D/evil.invalid',
  '?next=/%09%5Cevil.invalid',
  '?next=/%0A%5Cevil.invalid',
  '?next=%2F%2Fevil.invalid',
  '?next=/%5Cevil.invalid',
  '?next=/.//evil.invalid',
  '?next=%20//evil.invalid',
  '?next=javascript:alert(1)',
  '?next=https://evil.invalid',
  '?next=/%2F%2Fevil.invalid',
  '?next=/sign-in%3Fnext%3D/%2509/evil.invalid',
];

describe('nextPath', () => {
  for (const search of tries) {
    it(`stays on this site for ${search}`, () => {
      const path = nextPath(search, ORIGIN);
      expect({ path, leavesSite: leavesSite(path) }).toMatchObject({ leavesSite: false });
    });
  }
});
