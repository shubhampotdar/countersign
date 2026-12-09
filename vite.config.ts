import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// COUNTERSIGN_PORT (or PORT) is the API server's port, read as the server reads it; WEB_PORT is
// Vite's own. Setting both lets two development copies run side by side.
const apiPort = process.env.COUNTERSIGN_PORT ?? process.env.PORT ?? '4300';
const webPort = Number(process.env.WEB_PORT ?? 5173);

export default defineConfig({
  root: 'src/web',
  plugins: [react()],
  build: { outDir: '../../dist/web', emptyOutDir: true, chunkSizeWarningLimit: 1500 },
  server: {
    port: webPort,
    strictPort: true,
    proxy: { '/api': `http://localhost:${apiPort}` },
  },
});
