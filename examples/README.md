# Sample files

Workbooks and documents to upload or compare in the demo. The tour in
[docs/development.md](../docs/development.md) says which to use where.

| File                                        | What it is                                                                           |
| ------------------------------------------- | ------------------------------------------------------------------------------------ |
| `Harbor Way Model - as sent.xlsx`           | The Harbor Way model as Marcus downloaded it, with its version stamp                 |
| `Harbor Way Model - edited.xlsx`            | The same copy with operating expenses raised and the capital reserve formula changed |
| `Harbor Way Model - with a mistake.xlsx`    | The same edits, plus one year's net operating income typed over with a number        |
| `Harbor Way Model - from lender.xlsx`       | The lender's edits on a copy sent before stamping, so it has no stamp                |
| `Office Lease - as sent to tenant.docx`     | The lease as sent to the tenant (stamped: Main version 2)                            |
| `Office Lease - edited.docx`                | David's copy of the current lease with two paragraphs edited                         |
| `Office Lease - tenant comments.docx`       | The tenant's counsel's changes to the copy sent to them                              |
| `Bayview Portfolio Model - IC memo.xlsx`    | The 12-sheet Bayview model, for _Compare two files_                                  |
| `Bayview Portfolio Model - IC refresh.xlsx` | The same model after four rounds of changes                                          |

The stamps point at versions in the seeded database, and they match any freshly seeded one because
the seed writes the same bytes every time. A test fails when they no longer match what the seed
writes, and `npm run examples` writes them again, from a demo seeded in a temporary folder, without
touching `data/`.
