# Self-hosting

How to run Countersign for real: from a checkout or in a container, behind a reverse proxy, with
backups. Every setting is in [configuration](configuration.md); what the server defends against,
and what it leaves to you, is in [security](security.md).

## What it needs

- Node.js 22.13 or newer (the database is the built-in `node:sqlite`), or Docker.
- One folder for data (`COUNTERSIGN_DATA`): the database and the stored files. Nothing else is
  written anywhere.
- Memory: each engine worker takes up to 1.5 GB for a large file, and the server starts as many
  as half the machine's (or the container's) memory allows. `COUNTERSIGN_WORKER_MEMORY_MB` sets
  the total.

## From a checkout

```bash
npm ci
npm run build
COUNTERSIGN_DATA=/srv/countersign node --expose-gc dist/server/countersign.js serve
```

`--expose-gc` lets the engine free memory between the costliest steps of reading and writing a
large file, in its workers too. Without it the server runs the same, with less memory to spare. The
Docker image sets it.

`npm run build` writes `dist/web` (the web app) and `dist/server` (`countersign.js`, the server
and command line, and `worker.js`, the engine's worker, which must stay beside it). The bundle
holds every package except the worker pool, `piscina`, which must be in `node_modules`.

Open http://localhost:4300: a new data folder opens on the page that makes the first
administrator. `npm start` does the same from the source, building the web app first.

`node dist/server/countersign.js --help` lists the commands: `serve`, `migrate`, `user`, `backup`
and `restore` run the instance, and `diff`, `merge`, `verify-evidence` and `stamp` work on files
without it.

## Behind a reverse proxy

The server listens on this machine only (`127.0.0.1:4300`) unless told otherwise. Put a reverse
proxy in front that terminates TLS, and set:

```bash
COUNTERSIGN_BASE_URL=https://countersign.example.com
COUNTERSIGN_TRUST_PROXY=1
```

`COUNTERSIGN_BASE_URL` is where people open it: links use it, `https://` makes the session cookie
Secure, and requests naming any other host are refused (421). With `COUNTERSIGN_HOST=0.0.0.0` (any
address other machines can reach) the server will not start without it. Let uploads through: the
proxy's body limit must be at least `COUNTERSIGN_MAX_UPLOAD_MB`.

Load balancers and orchestrators can use `/healthz` (the process is up) and `/readyz` (the
database is open and the engine's workers are alive; 503 while draining). On SIGTERM the server
stops taking requests and lets those in progress finish within `COUNTERSIGN_SHUTDOWN_SECONDS`.

## In a container

**The image was not built on the machine these files were written on: Docker was not installed
there.** What could be checked without it was: the build (`npm run build`), the run stage's layout
started with the image's settings (health check, the web app, setup, a comparison in the worker, a
backup and a clean stop), and `tests/server/packaging.test.ts`, which holds the `Dockerfile`, the
compose file and the workflows to the rest of the repository. Build it once yourself before
relying on it.

```bash
docker compose up -d
```

[`docker-compose.yml`](../docker-compose.yml) builds the image from the
[`Dockerfile`](../Dockerfile), keeps the data in the `countersign-data` volume, and publishes port
4300 on `127.0.0.1` for a reverse proxy on the same host. Settings go in `.env` beside it (Compose
2.24 or newer reads it when present); `COUNTERSIGN_DATA`, `COUNTERSIGN_HOST`, `COUNTERSIGN_PORT` and
`COUNTERSIGN_DIST` belong to the image and are set by the compose file.

The image runs as the unprivileged `node` user, keeps everything in `/data`, has a health check,
and runs `countersign serve`. Inside it, `countersign` runs the command line:

```bash
docker compose exec countersign countersign user list
```

## Backups

`countersign backup` copies the database and every stored file it refers to into a new folder,
while the server runs:

```bash
COUNTERSIGN_DATA=/srv/countersign node dist/server/countersign.js backup /backups/countersign-2026-12-10
```

The database is copied in one consistent moment (SQLite's `VACUUM INTO`), each stored file is
checked against its hash, and `backup.json` records when, the schema's version, and how many files
and bytes. **A backup holds the instance's keys** (for version stamps, evidence signatures and
webhook secrets): keep it as safe as the data folder.

To restore, stop the server and restore into an empty data folder; a restore never overwrites
data:

```bash
COUNTERSIGN_DATA=/srv/countersign-restored node dist/server/countersign.js restore /backups/countersign-2026-12-10
```

It checks the database's integrity and every stored file's hash before copying anything, then
applies any migrations newer than the backup. Point `COUNTERSIGN_DATA` at the restored folder and
start the server.

**A backup is trusted as the database is.** The checks catch a stored file whose bytes do not
match its hash, and a damaged database; they cannot tell a database someone changed on purpose.
Anyone who can write to a backup can change the accounts, roles and keys in it, and a restore puts
that in place. Keep backups where only the operator can write, as well as read.

In a container, back up into the volume and copy the folder out:

```bash
docker compose exec countersign countersign backup /data/backups/2026-12-10
```

## One server per data folder

A data folder is served by one server at a time. A running server holds its folder: it says so
in the database every 5 seconds, and lets go when it stops. A second `countersign serve` on a
folder whose server is running refuses to start, naming the host and process that hold it, and
changes nothing. Commands (`countersign user …`, `backup`, `migrate`) are not servers, and run
beside it.

- **To restart**, stop the server and start it again: the new start goes in at once.
  `docker compose restart`, and `docker compose up -d` after a new build, stop the old container
  before starting the new one.
- **A server that died** without stopping (killed, or the machine lost power) holds the next start
  back for 15 seconds: the start says in the log that it is waiting, watches for a heartbeat, sees
  none, and starts in its place. A restored backup of a running server waits the same way. The
  start never compares the time the last server wrote with its own clock, so machines whose clocks
  differ, or a clock that is set meanwhile, cannot make it start beside a live server.
- **A rolling start** (a new server started on the same folder before the old one stops, as with
  two replicas, or a deployment that starts the new one first) does not work: the new one refuses
  while the old one lives. Deploy by stopping, then starting: one replica, and in Kubernetes
  `strategy: Recreate`. Two servers on one folder would each let go of the other's writes in
  flight, and a retry of those writes would not get their answer.
- A server that could not say it holds its folder for 15 seconds (its machine was suspended, say),
  and finds that another start has taken it meanwhile, stops rather than serve beside it. It exits
  with code 1 and logs why, so systemd or a container runtime sees that it failed.
- If the database file is read-only or the disk is full, the start says so in one line and exits.

## Upgrading

Stop the server, back up, replace the build (or the image), and start it: the server applies new
migrations as it starts. `countersign migrate` applies them without starting the server.

## The hosted demo

[`deploy/vercel`](../deploy/vercel) builds the public demo for Vercel: always demo mode, sample
people instead of accounts, a 10 MB upload limit and 50,000 cells per file (the engine runs in the
request's own thread there), and data that resets whenever the function goes cold. It is not a way
to host real data.

```bash
node deploy/vercel/build.mjs
```
