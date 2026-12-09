import { defineConfig } from 'vitest/config';

// Tests run in Node. A test that renders React components opts into a browser-like DOM by
// starting with the comment `// @vitest-environment jsdom`; tests/web/dom-setup.ts then removes
// what each test rendered.
export default defineConfig({
  test: {
    include: ['tests/**/*.test.{ts,tsx}'],
    environment: 'node',
    setupFiles: ['tests/web/dom-setup.ts'],
    testTimeout: 30000,
    coverage: { provider: 'v8', include: ['src/**'] },
  },
});
