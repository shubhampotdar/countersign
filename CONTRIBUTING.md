# Contributing

Thank you for looking. Bug reports, fixes, new comparisons and documentation are all welcome.

- **A bug or an idea:** open an [issue](https://github.com/shubhampotdar/countersign/issues/new/choose). For a wrong diff or merge, the most useful thing you can attach is the smallest pair of files that shows it.
- **A security problem:** do not open an issue. Follow [SECURITY.md](SECURITY.md).
- **A change:** for anything larger than a fix, open an issue first so the approach can be agreed before you spend time on it.

Everyone taking part is expected to follow the [code of conduct](CODE_OF_CONDUCT.md).

## Getting set up

You need Node.js 22.13 or newer. Nothing else: the database is the one built into Node, and there is no native module to compile.

```bash
npm install
```

```bash
npm run dev
```

That serves the API with reload on port 4300 and the web app with hot reload on port 5173. [docs/development.md](docs/development.md) covers the scripts, the sample data and the browser suite; [docs/architecture.md](docs/architecture.md) explains how the parts fit.

## How the code is organised

The code is in areas, and each area may import only what is listed for it. The type checker and the linter both enforce this, so a wrong import fails the build with a message that names it.

| Area         | What it is                                                  | May import                                                |
| ------------ | ----------------------------------------------------------- | --------------------------------------------------------- |
| `src/engine` | Reads, compares, merges and writes files                    | Nothing else in `src/`                                    |
| `src/shared` | The API contract and the vocabulary the screens share       | The engine's types                                        |
| `src/server` | The HTTP API, the database, the workflow rules              | `src/engine`, `src/shared`                                |
| `src/web`    | The React app                                               | `src/shared`, `src/engine/browser.ts`                     |
| `src/cli`    | The `countersign` command; its file commands need no server | `src/engine` (the entry point adds the server's commands) |

The engine standing alone is the rule that matters most. It is what lets the same code run in the server, in the browser and on the command line, and what keeps it testable with nothing but bytes in and a result out.

## What a change needs

1. **Tests come with it.** A bug fix has a test that failed before the fix. A new route has an integration test and a declared permission. A new limit has a test that reaches it.
2. **Types say what is true.** Strict TypeScript, no `any`. A non-null assertion needs a comment saying why it is safe. A function that can fail says so in its return type or throws a typed error.
3. **Small modules with one job.** No abstraction with a single user, no dead or commented-out code, no stub for something that does not exist yet.
4. **Input is checked once, at the edge.** Requests are validated against the schemas in `src/shared/api`; files are opened through the engine's guarded reader, which applies the limits. Code behind those edges trusts its types.
5. **Nothing secret is logged.** No passwords, tokens, file contents or formula text in a log line or an error message.
6. **Documentation changes in the same pull request.** A new setting appears in `docs/configuration.md` and `.env.example`. A new comparison appears in `docs/how-the-diff-works.md`.
7. **A performance claim comes with a script.** Numbers in the documentation come from `benchmarks/`, where anyone can run them again.
8. **A new dependency needs a reason.** Say in the pull request what it replaces and why writing it here would be worse. It must be compatible with GPL-3.0.

Comments say why, not what. Text a user reads is plain and specific: what happened, and what to do next.

## Before you open a pull request

```bash
npm run check
```

That runs the type checker (the whole tree, then each area), the linter, the format check and the unit and integration tests. While working you can run one area at a time: `npm run typecheck:engine`, `npm run test:web` and so on. `npm run format` fixes formatting.

If you changed what a screen does, also run the browser suite, which drives the whole workflow in a local Google Chrome:

```bash
npm run e2e
```

Keep a pull request to one change, and say in its description what is different for someone using Countersign and how you checked it. Write commit messages the same way: a short summary line, then why the change was needed.

## Licence

Countersign is licensed under [GPL-3.0-only](LICENSE). By contributing you agree that your contribution is licensed under the same terms. There is no contributor agreement to sign.
