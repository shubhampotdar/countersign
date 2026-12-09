# Configuration

Countersign reads its settings from environment variables whose names start with `COUNTERSIGN_`. It reads them once, when the server starts, and checks each one. A value it cannot use stops the server with a message that names the variable and says what it must be; the message never repeats the value, since a setting may one day hold a secret. A `COUNTERSIGN_` variable that is not a setting (a typo, most likely) is reported in the log as a warning and otherwise ignored. An empty variable counts as unset.

`.env.example` at the root of the repository lists every setting with its default. Copy it to `.env` for Docker Compose, or set the variables any other way your platform offers.

| Variable                    | Default         | What it sets                                                                                                                                                                                    |
| --------------------------- | --------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `COUNTERSIGN_DATA`          | `data`          | The data folder: the database (`countersign.db`) and the stored files (`blobs/`). A relative path is taken from the working directory. Back this folder up; it is everything Countersign knows. |
| `COUNTERSIGN_PORT`          | `4300`          | The port to listen on. When it is not set, `PORT` is read instead, since many hosting platforms set that one.                                                                                   |
| `COUNTERSIGN_HOST`          | every interface | The address to listen on, such as `127.0.0.1` to accept connections from this machine only (behind a reverse proxy on the same host).                                                           |
| `COUNTERSIGN_LOG_LEVEL`     | `info`          | The least important log lines written: `debug`, `info`, `warn` or `error`. At `info` there is one line per API request; at `debug`, one per file of the web app too.                            |
| `COUNTERSIGN_DIST`          | `dist/web`      | The built web app (`npm run build`). When the folder does not exist, only the API is served.                                                                                                    |
| `COUNTERSIGN_MAX_UPLOAD_MB` | `100`           | The largest file accepted in an upload, in megabytes, from 1 to 2048. Real financial models of a few hundred thousand cells are 20 to 60 MB.                                                    |

## The log

The server writes its log to standard output, one JSON object per line, for whatever collects your logs. Every line has `time`, `level` and `message`. A line about a request also has:

| Field                  | What it holds                                                                                                                                                                                                                                 |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `requestId`            | The request's id, also sent back in the `X-Request-Id` response header and in every error body. A request that arrives with an `X-Request-Id` of up to 64 letters, digits, `.`, `_` or `-` keeps it, so a proxy's id can be followed through. |
| `userId`               | Who made the request, when the request got as far as asking.                                                                                                                                                                                  |
| `method`, `route`      | The method and the route's pattern, such as `GET /api/change-requests/:id`. The URL itself is never logged.                                                                                                                                   |
| `status`, `durationMs` | The response's status and how long it took.                                                                                                                                                                                                   |

The log never holds a password, a token, a cookie, the contents of a file or the text of a formula. When something fails inside the server, the line records the error's type and where in the code it happened, not its message, which could quote the file being read.

## The database

When the server starts it brings the database up to date by applying, in order, every migration it has not had yet, each in one transaction. A database made by a newer version of Countersign is refused rather than changed: run that version, or restore a backup made before the upgrade.
