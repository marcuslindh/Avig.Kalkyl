# Samples

One small program per feature of Avig.Kalkyl. Each folder has the code (`Sample.cs`, the part between
`#region sample` and `#endregion`), a README with the code and what it gives, and a picture of the
result as Excel 365 shows it when there is something to see. The READMEs are written by the program,
and a test checks that they are what the samples give.

```
dotnet run --project samples/Avig.Kalkyl.Features                      (every sample, with pictures)
dotnet run --project samples/Avig.Kalkyl.Features -- --only 12-create-a-workbook
dotnet run --project samples/Avig.Kalkyl.Features -- --no-render       (no Excel needed)
```

| Sample | What it shows |
| --- | --- |
| [Results instead of exceptions](01-results/README.md) | Everything that can go wrong for a reason outside your code (a missing file, a damaged upload, a sheet name Excel refuses) returns a `Result` or `Result<T>` from [Avig.Result](https://www.nuget.org/packages/Avig.Result). |
| [Export and import a list of objects](02-export-and-import-objects/README.md) | Mark a `partial` class with `[KalkylRow]` and the source generator writes the code that turns an object into a row and a row back into an object, at compile time (no reflection). |
| [Typed lists in a file you build yourself](03-typed-lists-in-your-own-file/README.md) | `WriteAsync` and `ReadAsync` are also extension methods on a `SheetWriter` and a `SheetReader`, so a typed list can share a file with other sheets and get frozen panes or a filter first. |
| [Look at a mapping](04-look-at-a-mapping/README.md) | The mapping the generator writes is `Customer.KalkylMap`: its columns with their headers, formats and widths, and the conversion of an object to cells. |
| [Write a large report row by row](05-write-a-large-report/README.md) | `XlsxWriter` writes from the top down: add a sheet, write its rows, add the next sheet. |
| [Write to a stream, open from a stream](06-write-to-a-stream/README.md) | The streaming writer writes to any writable stream, also one that cannot seek, such as an HTTP response body; `leaveOpen: true` keeps the stream open after the writer. |
| [Read a large file row by row](07-read-a-large-file/README.md) | `XlsxReader` keeps one row in memory at a time. |
| [Take files that users upload](08-take-uploads/README.md) | An .xlsx is a zip file: a few kilobytes can unpack to gigabytes, and a small file can describe billions of cells. |
| [Values](09-values/README.md) | `CellValue` is text, a number, true or false, a date, an error or nothing. |
| [Cells and styles](10-cells-and-styles/README.md) | A `Cell` is a value, a formula or both, with a `Style`. |
| [Addresses and ranges](11-addresses-and-ranges/README.md) | Rows and columns count from 0 everywhere in the API. |
| [Create a workbook in memory](12-create-a-workbook/README.md) | `Workbook.Create` starts an empty workbook; `AddSheet` adds sheets. |
| [Edit an existing workbook](13-edit-a-workbook/README.md) | `Workbook.OpenAsync` reads a file into the document model. |
| [Rename, hide and remove sheets](14-rename-and-remove-sheets/README.md) | `Rename` gives a sheet a new name as renaming the tab in Excel does: formulas, defined names and charts that refer to it follow. |
| [Calculate formulas](15-calculate-formulas/README.md) | `RecalculateAsync` calculates the formulas as Excel 365 does, with its functions, and reports what it could not: circular references, unknown functions and formulas it cannot read. |
| [Dynamic arrays, LET and LAMBDA](16-dynamic-arrays/README.md) | A formula that gives an array spills into the cells beside and under it, as in Excel 365; `D1#` refers to the whole spill. |
| [Formulas in C# with Fx](17-typed-formulas-fx/README.md) | `Fx` has a method for every function, with Excel's arguments and types, so a formula is checked by the compiler: `Fx.Round("x", 0)` does not compile. |
| [Charts](18-charts/README.md) | `AddChart` puts a chart over a block of cells. |
| [Chart styling and combination charts](19-chart-styling/README.md) | A chart takes colours per point, data labels, fonts, gradients, axis settings and a second value axis. |
| [Pictures](20-pictures/README.md) | `Picture.FromFileAsync` or `Picture.FromBytes` reads a PNG, JPEG or GIF (and `Picture.FromSvg` an SVG); a file that is none of these is a failed result. |
| [Conditional formatting](21-conditional-formatting/README.md) | `AddConditionalFormat` adds the rules of Excel's Conditional Formatting menu: compare a cell with a value or a formula, a formula of your own, text that contains something, top and bottom, above and below average, duplicates, colour scales, data bars and icon sets. |
| [Shapes, groups and dashboards](22-shapes-and-dashboards/README.md) | Shapes (rectangles, arrows, text boxes and the rest of Excel's Insert, Shapes) take fills, gradients, outlines, shadows, text and links. |
| [Sheet view, frozen panes and links](23-sheet-view-and-links/README.md) | `SheetView` is how a sheet looks in Excel: gridlines, headings, zoom, tab colour, the selected cell and right-to-left. |
| [Pivot tables and slicers](24-pivot-tables-and-slicers/README.md) | `AddPivotTable` summarises a range as Excel's PivotTable Fields pane does: fields in rows, columns and filters, values with sum, count, average, min or max, a layout and a style. |
| [Pivot tables of a file](25-pivot-tables-of-a-file/README.md) | `PivotTables` and `PivotCaches` list what a file has: each table's sheet and cells, each cache's source, rows and fields. |
| [Excel tables](26-excel-tables/README.md) | `AddTable` makes a block of cells an Excel table (Insert, Table): a style, filter buttons and a totals row. |
| [Sparklines](27-sparklines/README.md) | `AddSparklines` puts small charts in cells, as Insert, Sparklines does: a line, columns or win/loss, one per row or column of the data. |
| [Rows, columns and notes](28-rows-columns-and-notes/README.md) | Rows and columns get heights, widths, hidden and outline levels (Data, Group). |
| [Printing and protection](29-printing-and-protection/README.md) | `PageSetup` is Excel's Page Layout tab: orientation, paper, fit to pages, margins, print area, rows repeated on every page, page breaks, and headers and footers with page numbers. |
| [Fitting, merging, sorting and filtering](30-fit-merge-sort-filter/README.md) | `Sort` orders rows as Excel's Sort dialog does, by several keys, with blanks last. |
| [Copy sheets and ranges](31-copy-sheets-and-ranges/README.md) | `CopySheet` copies a sheet with everything it has, as Move or Copy, Create a copy does: cells, styles, rules, charts, pictures, tables (with new names) and the sheet's own names. |
| [CSV files](32-csv-files/README.md) | `ImportCsvAsync` reads a CSV file into a sheet: the separator is found from the first line, and numbers and dates are read in the culture given. |
| [Comments](33-comments/README.md) | `AddComment` adds a threaded comment, Excel 365's Review, New Comment, with replies. |
| [Passwords](34-passwords/README.md) | `Workbook.Password` encrypts the file as Excel 365 does (Agile encryption): Excel asks for the password to open it. |
| [Data validation](35-data-validation/README.md) | `AddDataValidation` is Data, Data Validation: a drop-down list (written out or from cells), whole numbers, decimals, dates and lengths within limits, or a formula of your own. |
| [Rich text](36-rich-text/README.md) | `RichText` is text with runs in different formats in one cell: bold, italic, colours, sizes, fonts, superscript and subscript. |
| [Changing tables](37-changing-tables/README.md) | `AddTableRow` adds a row under a table's data: the totals row moves down and calculated columns get their formula. |
| [Named styles and themes](38-named-styles-and-themes/README.md) | `NamedStyle` gives a cell one of Excel's cell styles (Title, Heading 1–4, Good, Bad, Neutral, Total …) or a style of your own, which shows in Excel's gallery under its name. |
| [Borders and more cell formats](39-borders-and-cell-formats/README.md) | `CellBorder` draws lines on any side of a cell, in Excel's styles and colours. |
| [Defined names](40-defined-names/README.md) | `DefineName` gives a constant, a range or a formula a name, for the whole workbook or one sheet, as Formulas, Name Manager does. |
| [Listing and removing](41-listing-and-removing/README.md) | A sheet lists its notes, comments, links, conditional formats and data validations, the file's own and those added, and removes them: a note or a link by its cell, rules over a range (a rule keeps the cells outside it), as Excel's Clear and Delete do. |
| [Pictures and charts of a file](42-drawings-of-a-file/README.md) | `Drawings` lists the pictures, charts and shapes of a sheet, the file's own included, with their names and the cells they cover. |
| [Pictures in cells](43-pictures-in-cells/README.md) | `Cell.FromPicture` places a picture in a cell, as Excel 365's Place in Cell does: it is sized to the cell and moves, sorts and filters with it, unlike a picture over the cells. |
| [Find and replace](44-find-and-replace/README.md) | `Find`, `FindAll` and `Replace` work as Excel's Find and Replace dialog: in formulas or in the values shown, in notes, with Excel's wildcards (`*`, `?`, `~`), whole cells or parts, with or without case. |
| [Checkboxes in cells](45-checkboxes/README.md) | `Checkbox()` makes a cell with TRUE or FALSE a checkbox, as Excel 365's Insert, Checkbox does: a click in the cell ticks it, and formulas read the value. |
| [Typed lists in a workbook](46-typed-lists-in-a-workbook/README.md) | The `[KalkylRow]` types also work in the document model: `Write` puts a header and one row per item anywhere on a sheet, `WriteTable` makes them an Excel table, `Append` adds rows under the header a sheet has, and `Read` and `ReadTable` read them back, matched by the headers' names. |
| [Changing the charts of a file](47-changing-charts-of-a-file/README.md) | `ReadChart` reads a chart of a file: its title, types and series. |
| [Tracing formulas and keeping only values](48-trace-and-values/README.md) | `Precedents` gives the cells a formula reads, and `Dependents` the formulas that read a cell, directly or all the way, as Formulas, Trace Precedents and Trace Dependents do. |
| [AutoFill and subtotals](49-autofill-and-subtotals/README.md) | `AutoFill` continues a series as dragging the fill handle does: months and weekdays in the workbook's language, numbers along the straight line through the examples, dates, text with a number at the end, and formulas with their references moved. |
| [Goal Seek and iterative calculation](50-goal-seek-and-iteration/README.md) | `GoalSeekAsync` is What-If Analysis, Goal Seek: it changes one cell until a formula gives the value you want. |
| [Changing the rules and pivot tables of a file](51-changing-rules-and-pivot-tables/README.md) | The conditional formats and data validations of a file are changed by their place in the lists: their cells and formulas, or taken away; everything else they have stays. |
| [Combination charts and HTML](52-combination-charts-and-html/README.md) | `SetChartSeriesType` gives one series of a file's chart its own type (Change Series Chart Type), which makes a combination chart. |
| [Changing sparklines and splitting the window](53-sparkline-groups-and-split-panes/README.md) | `SparklineGroups` lists the sparkline groups of a sheet, the file's own first, with their settings, cells and data. |
| [Macros and active content](54-macros-and-active-content/README.md) | A workbook from outside may run code or reach out when it is opened: macros, ActiveX controls, links to other files, DDE, data connections and Power Query. |
| [Document properties](55-document-properties/README.md) | `Workbook.Properties` has what File, Info and the Properties dialog show: title, subject, author, keywords, comments, category, status, company, manager, the dates and the custom properties (text, a number, TRUE or FALSE, or a date). |
