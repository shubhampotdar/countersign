import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// PORT is the API server's port (the server reads the same variable); WEB_PORT is Vite's own.
// Setting both lets two development copies run side by side.
const apiPort = process.env.PORT ?? '4300';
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
