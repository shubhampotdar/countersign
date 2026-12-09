/** Development: API server with reload on :4300 and Vite with hot reload on :5173. */
import { spawn } from 'node:child_process';

const env = { ...process.env, NODE_OPTIONS: '--disable-warning=ExperimentalWarning' };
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
