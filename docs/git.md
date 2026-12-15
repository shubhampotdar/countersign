# Git

Git sees a workbook or a Word document as one binary blob: `git diff` says only that it changed,
and `git merge` stops at the first file both branches touched. The [command line](cli.md) can stand
in for both. As Git's **diff driver**, `countersign diff --git` prints what changed cell by cell
and word by word. As Git's **merge driver**, `countersign merge --git` merges the two branches'
changes three ways, the same merge an instance runs when a change request is merged.

> **How these drivers were tested.** They were tested without Git, by calling them the way Git
> does. `tests/cli/git-drivers.test.ts` runs the
> configured commands below through `sh -c`, from the top of a work tree, with what Git passes:
>
> - for the diff driver, the seven arguments (the path, then the old file, its hash and mode, then
>   the new file, its hash and mode), a temporary old file named as Git names it
>   (`XXXXXX_<name>`), and `/dev/null`, `.`, `.` for a side that does not exist; also the nine
>   arguments Git gives for a renamed file and the one it gives for an unmerged one;
> - for the merge driver, `%O`, `%A`, `%B` and `%P` replaced with quoted names of temporary files
>   in Git's form (`./.merge_file_XXXXXX`) and the path.
>
> The tests then check the output, the exit code and the file left in `%A`. The drivers have not
> been run under Git itself. If Git behaves differently from what is described here, please
> report it.

## Setting it up

1. **Put `countersign` on your `PATH`.** Use the small script in [the command line](cli.md),
   which runs a checkout's command line from anywhere. Git runs drivers through `sh`, so the
   script must be executable and found by `sh` as well as by your shell.

2. **Say which files use the drivers**, in the repository's `.gitattributes` (committed, so every
   clone has it):

   ```gitattributes
   *.xlsx diff=countersign merge=countersign
   *.xlsm diff=countersign merge=countersign
   *.docx diff=countersign merge=countersign
   ```

3. **Define the drivers**, in each clone's configuration. Git does not take commands from a
   repository, so this step is per clone, or once in `~/.gitconfig` with `--global`:

   ```bash
   git config diff.countersign.command 'countersign diff --git'
   ```

   ```bash
   git config merge.countersign.name 'Countersign three-way merge'
   ```

   ```bash
   git config merge.countersign.driver 'countersign merge --git %O %A %B %P'
   ```

A clone without step 3 still works. Git falls back to "Binary files differ" and to a plain
conflict on the file.

## git diff

With the diff driver, `git diff`, `git diff --staged` and `git diff <commit>` show each workbook
or document as `countersign diff` shows it. The output starts with a header line in Git's form,
then the changes:

```text
diff --countersign a/models/budget.xlsx b/models/budget.xlsx
Workbook: 1 cell changed
…
```

- A file added or deleted is described in one line (`Added: a workbook of 3 sheets and 97 cells.`).
- A renamed file shows the rename, then its changes.
- An unmerged file (in the middle of a merge) is named (`* Unmerged path …`). Its three versions
  are compared with `countersign merge` below.
- A file the driver cannot read (damaged, password-protected, over a limit) is named with the
  reason, in place of its changes.

The driver always exits 0, because Git stops the whole `git diff` at a driver that exits with
anything else.

Git uses external diff drivers in `git diff` by default. For `git log -p` and `git show`, add
`--ext-diff`. For Git's own "Binary files differ" output, use `git diff --no-ext-diff`.

## git merge

With the merge driver, a workbook or document both branches changed is merged when Git meets it,
in `git merge`, `git pull`, `git rebase` and `git cherry-pick`. What each branch changed (cells,
rows, columns, sheets, defined names, notes, rules, paragraphs, headers, footers, footnotes) is
merged on its own, so changes to different things never conflict.

`%A` is the current branch's version and plays Main's part. `%B` is the other branch's and plays
the draft's. `%O` is the version both started from.

- **Merged:** the driver writes the merged file over `%A` and exits 0. Git takes it as resolved.
  The file was written by patching the current branch's file where the merge allows it, and read
  back and checked against both branches before it was kept (the self-check). Its one-line summary
  and any notices go to the error stream, so they show in the terminal without mixing into Git's
  own output.
- **Not merged:** the driver leaves `%A` as the current branch had it and exits 1. Git reports a
  conflict in that file. This happens when both branches changed the same thing differently, when
  the self-check finds a change missing, when the merged file would hold a fault Excel or Word
  repairs on opening (a column inserted inside a table and calculated from cells by their addresses, say, which leaves a
  formula naming a table the rebuilt file does not have; the last line then says to make the change in Excel on top of the current
  branch), or when writing would lose parts the engine does not compare (see
  [limitations](limitations.md)). A version the driver cannot read also leaves a
  conflict, with exit code 3. The reason goes to the error stream, and each
  conflict is listed with its id, the three versions and the choices.

To finish a merge that stopped, decide the conflicts with the command line on the three versions
Git keeps for the file (stages 1, 2 and 3), then mark the file resolved:

```bash
git show :1:models/budget.xlsx > base.xlsx
```

```bash
git show :2:models/budget.xlsx > ours.xlsx
```

```bash
git show :3:models/budget.xlsx > theirs.xlsx
```

```bash
countersign merge base.xlsx ours.xlsx theirs.xlsx --out models/budget.xlsx --resolve 'cell|Inputs|4|2=draft'
```

```bash
git add models/budget.xlsx
```

In those choices `main` is the current branch (`ours`) and `draft` is the other (`theirs`).
Alternatively, take one branch's file whole with `git checkout --ours` or `--theirs`.

To let the driver write a merge that rebuilds the file and would lose parts (it names them on the
error stream either way), add `--accept-losses` to the driver line in step 3.

### Things to know

- **Rebase reverses the sides.** During `git rebase`, the current branch is the one being rebased
  onto, so `%A` (Main) is upstream's version and `%B` (the draft) is your commit being replayed.
  Conflicts are labelled the same way.
- **Criss-cross merges.** When a merge has more than one common ancestor, Git first merges the
  ancestors with the same driver. If that inner merge conflicts, the first ancestor's version
  stands in for the common one. Set `merge.countersign.recursive` to `binary` to skip the
  inner merge.
- **Git LFS** has not been tested. A file kept in LFS may reach the merge driver as an LFS pointer
  rather than the workbook. The driver then says the file is neither a workbook nor a document and
  leaves the conflict to you.
- Files other than `.xlsx`, `.xlsm` and `.docx` given to the drivers are refused as not a
  workbook or document: a diff names this in place of the changes, and a merge leaves a conflict.
