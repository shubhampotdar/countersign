/**
 * Runs before every test file. In files that opt into jsdom, unmount what each test rendered,
 * which Testing Library only does by itself when Vitest's globals are on (they are off here).
 * Files on Node have no `document` and skip it.
 */
import { afterEach } from 'vitest';

afterEach(async () => {
  if (typeof document === 'undefined') return;
  const { cleanup } = await import('@testing-library/react');
  cleanup();
});
