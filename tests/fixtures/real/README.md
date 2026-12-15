# Files saved by real Office

Every other test file in this repository is built by the tests themselves. The 38 files here were saved by Excel and Word, and two by LibreOffice. They carry what real programs write and a generated file does not: themes, printer settings, pivot caches, charts, comments, tracked changes, and the small differences between Office 2007, 2010, 2013, 2016, Excel for Mac and Excel Online.

## Where they come from

They are test data from [Apache POI](https://github.com/apache/poi), taken from `test-data/spreadsheet` and `test-data/document` at commit `0d74b63842846bab98681fba664a9153bdd288ae`. The bytes are unchanged. `manifest.json` lists each file's path in POI, its size and its SHA-256.

Apache POI is licensed under the Apache License 2.0. `LICENSE` and `NOTICE` in this folder are POI's own, and they apply to these files only, not to the rest of this repository.

## The files

"Saved by" and "Version" are what each file says about itself in `docProps/app.xml`. Version 12 is Office 2007, 14 is 2010, 15 is 2013, and 16 is 2016 or later.

| File                                       | Saved by                  | Version | Bytes     |
| ------------------------------------------ | ------------------------- | ------- | --------- |
| `docx/saut_page.docx`                      | LibreOffice               | 15.0000 | 2,959,626 |
| `docx/bug56075-changeTracking_on.docx`     | Microsoft Office Word     | 14.0000 | 12,606    |
| `docx/ComplexNumberedLists.docx`           | Microsoft Office Word     | 14.0000 | 14,458    |
| `docx/delins.docx`                         | Microsoft Office Word     | 12.0000 | 17,720    |
| `docx/FieldCodes.docx`                     | Microsoft Office Word     | 14.0000 | 17,034    |
| `docx/footnotes.docx`                      | Microsoft Office Word     | 12.0000 | 12,823    |
| `docx/HeaderFooterUnicode.docx`            | Microsoft Office Word     | 12.0000 | 15,079    |
| `docx/heading123.docx`                     | Microsoft Macintosh Word  | 12.0000 | 74,810    |
| `docx/IllustrativeCases.docx`              | Microsoft Office Outlook  | 12.0000 | 22,858    |
| `docx/PageSpecificHeadFoot.docx`           | Microsoft Office Word     | 12.0000 | 22,994    |
| `docx/rtl.docx`                            | LibreOffice               | 15.0000 | 6,838     |
| `docx/SampleDoc.docx`                      | Microsoft Office Word     | 12.0000 | 11,611    |
| `docx/testComment.docx`                    | Microsoft Office Word     | 16.0000 | 65,298    |
| `docx/TestDocument.docx`                   | Microsoft Office Word     | 12.0000 | 10,861    |
| `docx/TestTableCellAlign.docx`             | Microsoft Office Word     | 15.0000 | 11,712    |
| `docx/VariousPictures.docx`                | Microsoft Office Word     | 12.0000 | 103,677   |
| `docx/WordWithAttachments.docx`            | Microsoft Office Word     | 12.0000 | 144,959   |
| `xlsx/54084 - Greek - beyond BMP.xlsx`     | Microsoft Excel           | 12.0000 | 8,356     |
| `xlsx/58325_db.xlsx`                       | Microsoft Excel           | 14.0300 | 2,698,159 |
| `xlsx/comments.xlsx`                       | Microsoft Excel           | 12.0000 | 10,046    |
| `xlsx/DataValidations-49244.xlsx`          | Microsoft Excel           | 12.0000 | 10,705    |
| `xlsx/DateFormatTests.xlsx`                | Microsoft Macintosh Excel | 16.0300 | 12,394    |
| `xlsx/ExcelPivotTableSample.xlsx`          | Microsoft Excel           | 16.0300 | 19,460    |
| `xlsx/Formatting.xlsx`                     | Microsoft Excel           | 12.0000 | 8,847     |
| `xlsx/FormulaEvalTestData_Copy.xlsx`       | Microsoft Excel           | 15.0300 | 65,011    |
| `xlsx/NewStyleConditionalFormattings.xlsx` | Microsoft Excel           | 14.0300 | 13,378    |
| `xlsx/right-to-left.xlsx`                  | Microsoft Excel Online    | 16.0300 | 14,478    |
| `xlsx/SampleSS.strict.xlsx`                | Microsoft Excel           | 15.0300 | 10,006    |
| `xlsx/SampleSS.xlsx`                       | Microsoft Excel           | 12.0000 | 9,112     |
| `xlsx/shared_formulas.xlsx`                | Microsoft Excel           | 12.0000 | 10,137    |
| `xlsx/SimpleMacro.xlsm`                    | Microsoft Excel           | 14.0300 | 13,796    |
| `xlsx/simple-monthly-budget.xlsx`          | Microsoft Excel           | 16.0300 | 18,700    |
| `xlsx/StructuredReferences.xlsx`           | Microsoft Excel           | 16.0300 | 10,459    |
| `xlsx/Tables.xlsx`                         | Microsoft Excel           | 12.0000 | 54,387    |
| `xlsx/WithDrawing.xlsx`                    | Microsoft Excel           | 12.0000 | 101,696   |
| `xlsx/WithThreeCharts.xlsx`                | Microsoft Excel           | 12.0000 | 13,841    |
| `xlsx/WithVariousData.xlsx`                | Microsoft Excel           | 12.0000 | 10,603    |
| `xlsx/xlookup.xlsx`                        | Microsoft Excel Online    | 16.0300 | 12,031    |

Two are here for a reason beyond variety. `xlsx/SampleSS.strict.xlsx` is the same workbook as `xlsx/SampleSS.xlsx` saved as Strict Open XML, which uses different namespaces. `docx/rtl.docx` was saved by LibreOffice, the most common program after Word.

## Adding a file

Add files only from a source whose licence allows redistribution, and record them in `manifest.json` with the path they came from and their SHA-256. Do not add a file from your own work: it may hold names, figures or comments that should not be public.
