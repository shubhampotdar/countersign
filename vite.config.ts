import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// COUNTERSIGN_PORT (or PORT) is the API server's port, read as the server reads it; WEB_PORT is
// Vite's own. Setting both lets two development copies run side by side.
const apiPort = process.env.COUNTERSIGN_PORT ?? process.env.PORT ?? '4300';
const webPort = Number(process.env.WEB_PORT ?? 5173);

export default defineConfig({
  root: 'src/web',
  plugins: [react()],
  build: {
    outDir: '../../dist/web',
    emptyOutDir: true,
    chunkSizeWarningLimit: 1500,
    // the code uses ES2023 (toSorted, findLast) and nothing polyfills it: these are the first
    // versions with all of it. Vite's default would also allow Firefox 114, which has not.
    target: ['chrome111', 'edge111', 'firefox115', 'safari16.4'],
  },
  server: {
    port: webPort,
    strictPort: true,
    // the app's own modules live in src/web/api, which Vite serves at /api/*.ts: only the rest of
    // /api is the server's
    proxy: { '^/api/(?!.*\\.tsx?(?:\\?|$))': `http://localhost:${apiPort}` },
  },
});
