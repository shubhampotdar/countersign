/**
 * Development: the API server with reload (COUNTERSIGN_PORT, default 4300) and Vite with hot reload
 * (WEB_PORT, default 5173), which proxies /api to the server. The server runs in demo mode unless
 * COUNTERSIGN_DEMO is set: COUNTERSIGN_DEMO=false npm run dev to work on sign-in.
 */
import { spawn } from 'node:child_process';

const env = {
  ...process.env,
  COUNTERSIGN_DEMO: process.env.COUNTERSIGN_DEMO ?? 'true',
  NODE_OPTIONS: '--disable-warning=ExperimentalWarning',
};
const children = [
  spawn('npx', ['tsx', 'watch', 'src/server/index.ts'], { stdio: 'inherit', env }),
  spawn('npx', ['vite'], { stdio: 'inherit', env }),
];

function stop(): void {
  for (const child of children) child.kill();
  process.exit(0);
}
process.on('SIGINT', stop);
process.on('SIGTERM', stop);
