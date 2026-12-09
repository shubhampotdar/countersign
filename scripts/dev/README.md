# Developer scripts

Console tools for working on the engine and the workflow; not part of the app or the tests. Run
them from the repository root.

The first three build the seeded workbooks and documents in memory from `scripts/lib/scenarios.ts`
and need no database. The last two read a database: the one in `COUNTERSIGN_DATA` if set,
otherwise the local demo in `data/`.

**`npx tsx scripts/dev/diff-scenarios.ts [filter] [-v]`**
Prints the engine's diff of every seeded version pair (Bayview, Fund II, the purchase agreement):
the summary, each changed sheet's counts and structural changes, the first few edits (all of them
with `-v`) and the time taken. Use it after changing the diff or how changes are classified.

**`npx tsx scripts/dev/merge-scenarios.ts`**
Prints the three-way merges behind the seeded Bayview requests: each conflict with both sides and
its options, the writer chosen, its notices, the self-check and timings. Use it after changing
merging or the writers.

**`npx tsx scripts/dev/trace-outputs.ts`**
Prints, for each open Bayview request, every key output that moved and the edits that drive it.
Use it after changing output tracing.

**`npx tsx scripts/dev/inspect-db.ts`**
Prints every change request (diff summary, checks, conflicts and blockers or the merge record,
key-output impact), then every version of every file with its writer and chart count. Use it to
check a database after `npm run reset` or a demo session.

**`npx tsx scripts/dev/profile-cr.ts <change request id>`**
Prints the time of each workflow step the change-request page needs, cold and then warm. Use it
when a change-request page is slow.
