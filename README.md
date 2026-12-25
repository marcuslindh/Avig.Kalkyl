# Avig.Kalkyl

Read, write, edit and calculate Excel `.xlsx` files in .NET. Three ways in, one package:

- **Typed lists** — `[KalkylRow]` classes are written and read as lists; a source generator writes
  the mapping, so there is no reflection.
- **Streaming** — `XlsxReader` and `XlsxWriter` read and write a row at a time with flat memory
  use, however large the file.
- **Document** — `Workbook` opens a file, lets you change any cell, recalculates formulas with a
  built-in engine of 300+ functions, and saves it with everything it does not understand
  (comments, macros, other programs' extensions) left as it was.

Beyond values and formulas: fonts, fills, number formats, frozen panes, filters and sheet views;
charts (column, bar, line, area, pie, doughnut, scatter, and combinations of them, styled down to
the point), pictures including SVG, shapes and groups with gradients, shadows and links,
conditional formatting and cell links, from both writers and also in files that already have
their own; pivot tables, slicers and GETPIVOTDATA in the document model. Files from outside are
read within limits you set, with a strict zip check, and the macros, links and data connections
they carry are reported and can be taken out. The [gallery](#gallery) shows what that adds up
to.

Expected failures come back as [Avig.Result](https://www.nuget.org/packages/Avig.Result) values
instead of exceptions. No dependencies besides Avig.Result and Avig.OpenXml (the package layer it
shares with Avig.Ord). Safe for trimming and Native AOT.

```
dotnet add package Avig.Kalkyl
```

Every example below is a test in `tests/Avig.Kalkyl.Tests/ReadmeExamples.cs` that runs on every
build, and a test checks that the code here is the same as there. They need `using Avig;` and
`using Avig.Kalkyl;`, and the examples with shapes, pictures or chart styling also
`using Avig.OpenXml.Drawing;`, and follow this repository's style (explicit types, `== true`),
which your code does not have to.

The drawing types (`Shape`, `Fill`, `Outline`, `Shadow`, `TextFont`, `ShapeText`, `Picture`,
`ShapeGroup`, `DrawingBounds`, `Hyperlink`, `ChartType`, `ChartAxis`, `DataLabels` …) are
DrawingML, the same in Excel, PowerPoint and Word, and live in the namespace
`Avig.OpenXml.Drawing` of the package Avig.OpenXml, which Avig.Kalkyl depends on and Avig.Ord and
Avig.Bildspel share. What is Excel's stays here: the anchors to cells, the drawing part, charts
whose series point to cells (`Chart`, `ChartSeries`), `Hyperlink.ToCell`, pivot tables and
slicers.

## Which way in?

| You want to | Use | Scenario |
| --- | --- | --- |
| Export a list of objects, or import one | `Xlsx.WriteAsync`, `Xlsx.ReadAsync` | [1](#1-export-and-import-a-list-of-objects) |
| Several typed lists in one file, with your own sheet settings | `SheetWriter.WriteAsync`, `SheetReader.ReadAsync` | [2](#2-typed-lists-in-a-file-you-build-yourself) |
| Write a large report, row by row | `XlsxWriter`, `SheetWriter` | [4](#4-write-a-large-report-row-by-row) |
| Send a file to an HTTP response | `XlsxWriter.CreateAsync(stream)` | [5](#5-write-to-a-stream) |
| Read a large file, row by row | `XlsxReader`, `SheetReader`, `Row` | [6](#6-read-a-large-file-row-by-row) |
| Take files that users upload | `KalkylLimits`, `ErrorKind()` | [7](#7-take-files-that-users-upload) |
| Style cells: fonts, fills, number formats, alignment | `Cell`, `Style` | [9](#9-cells-and-styles) |
| Create a workbook in memory, with formulas | `Workbook.Create`, `Worksheet` | [11](#11-create-a-workbook-in-memory) |
| Change cells in an existing file and save it | `Workbook.OpenAsync`, `Worksheet` | [12](#12-edit-an-existing-workbook), [13](#13-open-from-and-save-to-a-stream) |
| Calculate formulas, or one formula on its own | `RecalculateAsync`, `Evaluate` | [14](#14-calculate-formulas) |
| Add charts, pictures or conditional formatting | `AddChart`, `AddPicture`, `AddConditionalFormat` | [15](#15-charts)–[17](#17-conditional-formatting) |
| Build a dashboard: cards, buttons that link to sheets, SVG icons, styled charts | `AddShape`, `AddGroup`, `Picture.FromSvg`, `Chart` options, `SheetView` | [20](#20-shapes-groups-and-dashboards)–[22](#22-sheet-view-and-cell-links) |
| Summarise data in pivot tables with slicers, and read them in formulas | `AddPivotTable`, `AddSlicer`, `GETPIVOTDATA` | [23](#23-pivot-tables-and-slicers) |
| Make a block of cells an Excel table with a totals row, and refer to it by name | `AddTable`, `Fx.Table`, `Workbook.Tables` | [24](#24-excel-tables) |
| Show a trend in a cell with sparklines | `AddSparklines`, `SetSparklines`, `RemoveSparklines` | [25](#25-sparklines), [51](#51-changing-sparklines-and-splitting-the-window) |
| Set row heights, hide and group rows and columns, insert and delete them, add notes | `SetRowHeight`, `GroupRows`, `InsertRows`, `AddNote` | [26](#26-rows-columns-and-notes) |
| Set up printing and protect a sheet | `PageSetup`, `Protection` | [27](#27-printing-and-protection) |
| Find macros, links and connections in a file from outside, and take them out | `Workbook.ActiveContent`, `RemoveActiveContent` | [18](#18-macros), [19](#19-active-content) |
| Set the title, author, company and custom properties of a file | `Workbook.Properties` | [52](#52-document-properties) |
| Start from a finished workbook | the samples below | [Gallery](#gallery) |
| See every feature in a small program, with what it gives | one sample per feature | [Samples](samples/Avig.Kalkyl.Features/README.md) |

## Gallery

Every feature also has a small, runnable program in
[samples/Avig.Kalkyl.Features](samples/Avig.Kalkyl.Features/README.md) (55 of them), each with a README: what
it does, the code, what it prints, and Excel's picture of the result. The gallery shows finished workbooks.

Eight workbooks made with this package alone, as Excel 365 shows them. Each is a `Build()`
method in [samples/Avig.Kalkyl.Samples](samples/Avig.Kalkyl.Samples) that uses only the public
API. `dotnet run --project samples/Avig.Kalkyl.Samples` writes them to `artifacts/gallery` and,
on a machine with Excel, takes these pictures again.

[![A dark project dashboard with a navigation column, four KPI cards, a column chart with a smooth line, a doughnut gauge, a funnel and an area chart](docs/images/gallery/project-dashboard.png)](samples/Avig.Kalkyl.Samples/ProjectDashboard.cs)

**[Project dashboard](samples/Avig.Kalkyl.Samples/ProjectDashboard.cs)** — drawings only: menu
buttons with SVG icons that link to the other sheets, gradient KPI cards, one month picked out in
a combination chart, a doughnut gauge, a funnel of stacked bars and a gradient area.

[![A light sales dashboard with Region and Product slicers, four key figures, a monthly column chart, a doughnut, a bar chart and a table of regions](docs/images/gallery/sales-dashboard.png)](samples/Avig.Kalkyl.Samples/SalesDashboard.cs)

**[Sales dashboard](samples/Avig.Kalkyl.Samples/SalesDashboard.cs)** — three pivot tables over
384 order lines, two slicers that filter them all, and key figures and charts on GETPIVOTDATA,
so everything follows a click on a slicer.

| | |
| --- | --- |
| [![Profit and loss statement](docs/images/gallery/profit-and-loss.png)](samples/Avig.Kalkyl.Samples/ProfitAndLoss.cs) | [![Budget against actual](docs/images/gallery/budget-vs-actual.png)](samples/Avig.Kalkyl.Samples/BudgetVsActual.cs) |
| **[Profit and loss](samples/Avig.Kalkyl.Samples/ProfitAndLoss.cs)** — subtotals as formulas, colour scales, data bars, arrows against the budget, frozen headings. | **[Budget against actual](samples/Avig.Kalkyl.Samples/BudgetVsActual.cs)** — variance formulas in red and green, cards, and the share of budget used per department. |
| [![Project plan with a Gantt chart](docs/images/gallery/project-plan.png)](samples/Avig.Kalkyl.Samples/ProjectPlan.cs) | [![Invoice](docs/images/gallery/invoice.png)](samples/Avig.Kalkyl.Samples/Invoice.cs) |
| **[Project plan](samples/Avig.Kalkyl.Samples/ProjectPlan.cs)** — a Gantt chart in shapes placed in points: bars that fill with progress, milestones, a today line. | **[Invoice](samples/Avig.Kalkyl.Samples/Invoice.cs)** — a Swedish invoice with an SVG logo, line items, VAT and rounding as formulas. |
| [![Customer and staff scorecard](docs/images/gallery/scorecard.png)](samples/Avig.Kalkyl.Samples/Scorecard.cs) | [![100 000 orders from the streaming writer](docs/images/gallery/large-export.png)](samples/Avig.Kalkyl.Samples/LargeExport.cs) |
| **[Scorecard](samples/Avig.Kalkyl.Samples/Scorecard.cs)** — doughnut gauges, traffic lights, colour scales and data bars per team, a trend against its target. | **[Large export](samples/Avig.Kalkyl.Samples/LargeExport.cs)** — 100 000 rows from the streaming writer with banding, a filter, frozen headings and conditional formatting. |

## 0. Results instead of exceptions

Anything that can go wrong for a reason outside your code (a missing file, a damaged upload, a
sheet name Excel refuses) returns a `Result` or `Result<T>`. `IsFailure(out error, out status,
out value)` gives either the error and its `ResultStatus`, or the value, in one call.

<!-- example: result-pattern -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

// One call gives either the error and its status, or the value.
if (opened.IsFailure(out string? error, out ResultStatus status, out Workbook? book) == true)
{
    Console.WriteLine($"{status}: {error}");   // NotFound: 'budget.xlsx' does not exist.

    return;
}

// When only success matters, or only the value:
bool saved = (await book.SaveAsync("copy.xlsx")).IsSuccess(out _, out _);

if (book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == true)
{
    Console.WriteLine($"{sheet.Name}, saved: {saved}");
}
```

## 1. Export and import a list of objects

Mark a `partial` class with `[KalkylRow]`. The source generator writes the code that turns an
object into a row and a row into an object, at compile time.

<!-- example: typed-row-type -->
```csharp
public enum CustomerLevel
{
    Basic,
    Gold,
}

[KalkylRow]
public partial class Customer
{
    [KalkylColumn("Name", Width = 30, Order = 0)]
    public required string Name { get; init; }

    [KalkylColumn(NumberFormat = "# ##0.00")]
    public decimal Balance { get; init; }

    public DateOnly? Since { get; init; }

    public CustomerLevel Level { get; init; }

    [KalkylIgnore]
    public string Notes { get; set; } = "";
}
```

<!-- example: typed-write-read -->
```csharp
List<Customer> customers =
[
    new() { Name = "Ada Lovelace", Balance = 1234.5m, Since = new DateOnly(2024, 3, 1), Level = CustomerLevel.Gold },
    new() { Name = "Alan Turing", Balance = -20m, Level = CustomerLevel.Basic },
];

Result written = await Xlsx.WriteAsync("customers.xlsx", customers, "Customers");

await foreach (Result<Customer> row in Xlsx.ReadAsync<Customer>("customers.xlsx", "Customers"))
{
    if (row.IsFailure(out string? error, out _, out Customer? customer) == true)
    {
        // Cell B3 (row 2, column 1) in 'Customers', column 'Balance', holds 'abc', which is not a number.
        Console.WriteLine(error);

        continue;
    }

    Console.WriteLine($"{customer.Name}: {customer.Balance} ({customer.Level})");
}
```

- The type must be `partial` and have a public parameterless constructor. It can be a class or a
  record.
- Supported property types: `string`, `int`, `long`, `short`, `byte`, `double`, `float`,
  `decimal`, `bool`, `DateTime`, `DateOnly`, `TimeOnly`, `Guid`, enums (by name), `CellValue`,
  and their nullable forms.
- `[KalkylColumn("Header")]` sets the header; `Order`, `NumberFormat` and `Width` set the
  position, the format and the width when writing. `[KalkylIgnore]` leaves a property out.
- A non-nullable property is a required column. A missing required column gives one Invalid
  result and nothing more; a bad cell gives an Invalid result for that row, and reading goes on.
- Headers are matched without regard to order, case or surrounding spaces. Numbers, dates and
  booleans stored as text (`"1,5"`, `"2026-01-02"`, `"ja"`) are understood.
- The generator reports what it cannot map at compile time: KALK001 (type not partial), KALK002
  (property type not supported), KALK003 (no public parameterless constructor), KALK004 (nested
  or generic type). KALK010–KALK012 are the formula analyzer's, in [14](#14-calculate-formulas).

## 2. Typed lists in a file you build yourself

`WriteAsync` and `ReadAsync` are also extension methods on a `SheetWriter` and a `SheetReader`,
so a typed list can share a file with other sheets, and get frozen panes or a filter. Both take
an `IEnumerable<T>`, and `WriteAsync` also an `IAsyncEnumerable<T>`, which is written as it
arrives.

<!-- example: typed-streaming -->
```csharp
if ((await XlsxWriter.CreateAsync("export.xlsx")).IsSuccess(out XlsxWriter? writer) == true)
{
    await using (writer)
    {
        // A sheet with settings of its own, then the typed rows: a header row and one row per item.
        if ((await writer.AddSheetAsync("Customers")).IsSuccess(out SheetWriter? sheet) == true)
        {
            sheet.FreezePanes(1);
            sheet.EnableAutoFilter();
            await sheet.WriteAsync(LoadCustomers());
        }

        // An IAsyncEnumerable is written as it arrives, for example straight from a database.
        if ((await writer.AddSheetAsync("Stream")).IsSuccess(out SheetWriter? streamed) == true)
        {
            await streamed.WriteAsync(LoadCustomersAsync());
        }
    }
}

if ((await XlsxReader.OpenAsync("export.xlsx")).IsSuccess(out XlsxReader? reader) == true)
{
    await using (reader)
    {
        if (reader.Sheet("Stream").IsSuccess(out SheetReader? sheet) == true)
        {
            await foreach (Result<Customer> row in sheet.ReadAsync<Customer>())
            {
                if (row.IsSuccess(out Customer? customer) == true)
                {
                    Console.WriteLine(customer.Name);
                }
            }
        }
    }
}
```

## 3. Look at a mapping

The generated mapping is `Customer.KalkylMap`: its columns, and the conversion of an object to
cells. (`KalkylCells` and `MappedRow` are used by the generated code and hidden from IntelliSense.)

<!-- example: typed-map -->
```csharp
KalkylMap<Customer> map = Customer.KalkylMap;

foreach (KalkylColumnInfo column in map.Columns)
{
    Console.WriteLine($"{column.Header}: required {column.Required}, format {column.NumberFormat}, width {column.Width}");
}

IReadOnlyList<Cell> cells = map.ToCells(new Customer { Name = "Ada", Balance = 10m });
```

## 4. Write a large report row by row

`XlsxWriter` writes from the top down: add a sheet, write its rows, add the next sheet. Memory
use stays flat however many rows are written, but for the shared strings: text goes into them as
Excel writes it, each text once, which makes a column of repeated values small. The table is held
until the file is finished, up to a million texts or 50 million characters, after which the text
goes into the cells; `SharedStrings = false` puts all text into the cells. Column widths and frozen
panes come before the first row, since they go at the top of the sheet in the file; the filter,
charts, pictures and rules can be added at any time before the sheet is finished. If the stream
breaks or the write is cancelled, the exception reaches you as it was and the writer cannot be used again.

<!-- example: stream-write -->
```csharp
Result<XlsxWriter> created = await XlsxWriter.CreateAsync("report.xlsx");

if (created.IsFailure(out string? error, out _, out XlsxWriter? writer) == true)
{
    Console.WriteLine(error);   // the folder is missing, the file is open in Excel ...

    return;
}

await using (writer)
{
    // A name Excel refuses (too long, one of : \ / ? * [ ], already taken) is Invalid or Conflict.
    if ((await writer.AddSheetAsync("Sales")).IsFailure(out string? refused, out _, out SheetWriter? sheet) == true)
    {
        Console.WriteLine(refused);

        return;
    }

    // Widths and frozen panes go at the top of the sheet in the file: set them before the first row.
    sheet.SetColumnWidth(0, 24);
    sheet.SetColumnWidth(2, 14);
    sheet.FreezePanes(1);
    sheet.EnableAutoFilter();

    await sheet.WriteRowAsync([Cell.Of("Product").Bold().Background("#DDEBF7"), Cell.Of("Units").Bold(), Cell.Of("Sold on").Bold(), Cell.Of("Paid").Bold()]);

    for (int index = 0; index < 10_000; index++)
    {
        await sheet.WriteRowAsync(["Product " + index, index % 17, new DateTime(2026, 1, 1).AddDays(index % 365), index % 3 != 0]);
    }

    int last = sheet.RowCount;
    await sheet.WriteRowAsync([Cell.Of("Total").Bold(), Cell.FromFormula($"SUM(B2:B{last})").Bold()]);

    // Adding the next sheet finishes this one; it cannot be written to afterwards.
    if ((await writer.AddSheetAsync("Notes")).IsSuccess(out SheetWriter? notes) == true)
    {
        await notes.WriteRowAsync(["Written by Avig.Kalkyl", DateTime.UtcNow]);
    }

    Console.WriteLine($"{writer.Sheets.Count} sheets, '{sheet.Name}' (index {sheet.Index}) finished: {sheet.IsFinished}");
}
```

## 5. Write to a stream

<!-- example: stream-write-to-stream -->
```csharp
// Any writable stream, also one that cannot seek, such as an HTTP response body.
// leaveOpen: true, so that the response is not closed with the writer.
await using XlsxWriter writer = await XlsxWriter.CreateAsync(response, leaveOpen: true);

if ((await writer.AddSheetAsync("Export")).IsSuccess(out SheetWriter? sheet) == true)
{
    await sheet.WriteRowAsync(["Exported", DateTime.UtcNow]);
}

await writer.CompleteAsync();   // or let `await using` complete it
```

## 6. Read a large file row by row

`XlsxReader` keeps one row in memory at a time. A row is a snapshot: `row[column]` is a `Cell`,
an empty one past the last cell, and the `TryGet…` methods convert as Excel would show the value.
Empty rows in the file are skipped; `Row.Index` is the row's real position.

<!-- example: stream-read -->
```csharp
Result<XlsxReader> opened = await XlsxReader.OpenAsync("big.xlsx");

if (opened.IsFailure(out string? error, out _, out XlsxReader? reader) == true)
{
    Console.WriteLine(error);

    return;
}

await using (reader)
{
    foreach (SheetInfo info in reader.Sheets)
    {
        Console.WriteLine($"{info.Index}: {info.Name} ({info.Visibility})");
    }

    Console.WriteLine($"Dates count from 1904: {reader.Uses1904Dates}");

    if (reader.Sheet("Sales").IsSuccess(out SheetReader? sheet) == true)   // or reader.Sheet(0)
    {
        await foreach (Row row in sheet.ReadRowsAsync())
        {
            if (row.Index == 0 || row.IsEmpty == true)
            {
                continue;   // the header, and rows that are there but hold nothing
            }

            if (row.TryGetText(0, out string? product) == true
                && row.TryGetNumber(1, out double units) == true
                && row.TryGetDate(2, out DateTime soldOn) == true
                && row.TryGetBool(3, out bool paid) == true)
            {
                Console.WriteLine($"{product}: {units} on {soldOn:yyyy-MM-dd}, paid {paid}");
            }

            Cell fifth = row[4];   // beyond the last cell: an empty cell
            Console.WriteLine($"{row.ColumnCount} columns, {row.Cells.Count} cells; E is empty: {fifth.IsEmpty}");
        }
    }
}
```

## 7. Take files that users upload

An .xlsx is a zip file: a few kilobytes can unpack to gigabytes, and a small file can describe
billions of cells. Limits are on by default and fit any workbook people make by hand; lower them
for uploads, and give the work a time limit with the `CancellationToken` every call takes. The
error message is for your log; `ErrorKind()` chooses the message for the user.

<!-- example: upload -->
```csharp
// The default limits fit files people make by hand; lower them for uploads, and limit the time too.
KalkylLimits limits = KalkylLimits.Default with { MaxCells = 1_000_000, MaxUncompressedBytes = 100_000_000 };

using CancellationTokenSource timeout = new(TimeSpan.FromSeconds(10));

Result<XlsxReader> opened = await XlsxReader.OpenAsync(upload, limits, leaveOpen: true, timeout.Token);

if (opened.IsFailure(out string? error, out _, out XlsxReader? reader) == true)
{
    // The error names paths and cell contents: log it, and show the user a message of your own.
    Console.WriteLine($"Upload rejected: {error}");

    return opened.ErrorKind() switch
    {
        KalkylErrorKind.TooLarge => "The file is too large.",
        KalkylErrorKind.NotXlsx => "Upload an .xlsx file.",
        KalkylErrorKind.Damaged => "The file is damaged.",
        _ => "The file could not be read.",
    };
}

await using (reader)
{
    if (reader.Sheet(0).IsSuccess(out SheetReader? sheet) == false)
    {
        return "The file has no sheets.";
    }

    try
    {
        await foreach (Row row in sheet.ReadRowsAsync(timeout.Token))
        {
            Console.WriteLine(row.Cells.Count);
        }
    }
    catch (InvalidDataException damaged)
    {
        // A row damaged half-way through the file is found when it is reached.
        Console.WriteLine($"{damaged.ErrorKind()}: {damaged.Message}");

        return "The file is damaged.";
    }
}

// The document model takes the same limits and keeps them for its formulas: Workbook.Limits.
// A file you made yourself can be opened without them.
if ((await Workbook.OpenAsync("upload.xlsx", KalkylLimits.Unlimited)).IsSuccess(out Workbook? book) == true)
{
    Console.WriteLine(book.Limits.MaxArrayCells);
}

return "ok";
```

| Limit | Default | What it stops |
| --- | --- | --- |
| `MaxUncompressedBytes` | 1 GiB | The parts unpacking to more than this together. This is checked from the zip directory before anything is read, and each part is also held to the size its header gives, so a header cannot lie. A stream that is not seekable is not copied past this either. |
| `MaxCells` | 20 million | The document model holding more cells. `XlsxReader` keeps one row at a time and is not affected. |
| `MaxSharedStrings` | 10 million | More shared strings. They are read into memory when the file is opened, by `XlsxReader` too. |
| `MaxArrayCells` | 10 million | One array in a formula holding more values, for example `A1:A100000*TRANSPOSE(A1:A100000)`. A larger one gives `#NUM!`, and so do the arrays of one formula holding more than twice this together. Sums, counts and the *IF functions over whole columns read only the cells that are there, so `SUM(A:XFD)` is quick however far away the last cell is. |
| `StrictZip` | on | A zip file that says two things: a local header that differs from the zip directory, entries that overlap, or bytes before, between or after the entries. Such a file can show a virus scanner one workbook and Excel another, and no spreadsheet program writes one. It is damaged. Also on in `Unlimited`. |

`KalkylLimits.Unlimited` turns them off for files you made yourself. More on what is always
checked under [Files from outside](#files-from-outside).

## 8. Values

`CellValue` is one of `Text`, `Number`, `Bool`, `Date`, `Error` or nothing. Excel stores dates as
numbers with a date format; the reader turns them back into `DateTime`, including the made-up
29 February 1900 and workbooks that count from 1904.

<!-- example: values -->
```csharp
CellValue text = "Ada";                          // implicit from string, double, int, long, decimal, bool, DateTime, DateOnly
CellValue number = CellValue.Number(42.5);
CellValue date = new DateOnly(2026, 11, 24);
CellValue error = CellValue.Error("#N/A");
CellValue nothing = CellValue.Empty;

foreach (CellValue value in new[] { text, number, date, error, nothing, CellValue.Bool(true), CellValue.Text("x"), CellValue.Date(DateTime.UtcNow.Date) })
{
    string kind = value.Kind switch
    {
        CellKind.Text => "text",
        CellKind.Number => "number",
        CellKind.Bool => "true or false",
        CellKind.Date => "date",
        CellKind.Error => "error",
        _ => "empty",
    };

    Console.WriteLine($"{value} is {kind}");
}

if (number.TryGetNumber(out double amount) == true && date.TryGetDate(out DateTime day) == true && error.TryGetError(out string? code) == true)
{
    Console.WriteLine($"{amount}, {day:d}, {code}");
}

if (text.TryGetText(out string? name) == true && CellValue.Bool(false).TryGetBool(out bool flag) == true)
{
    Console.WriteLine($"{name} {flag}");
}

Console.WriteLine($"A cell holds at most {CellValue.MaxTextLength} characters; empty: {nothing.IsEmpty}");
```

## 9. Cells and styles

A `Cell` is a value, an optional formula and a `Style`. `Style` is an immutable record compared
by value: equal styles share one entry in the file, so styling every cell on its own never hits
Excel's limit of about 64 000 styles. When reading, font, fill, number format and alignment are
filled in. Text written with `Cell.Of` or as a value is always text, even when it starts with `=`;
only `Cell.FromFormula` and `Worksheet.SetFormula` make formulas, so never give them text from a
user.

<!-- example: styles -->
```csharp
Cell plain = "Total";                                   // implicit, like CellValue
Cell styled = Cell.Of(1234.5)
    .Bold()
    .Italic()
    .Underline()
    .Font("Arial")
    .FontSize(12)
    .FontColor("#C00000")
    .Background("#FFF2CC")
    .NumberFormat("# ##0.00 \"kr\"")
    .Align(HorizontalAlignment.Right)
    .Align(VerticalAlignment.Top)
    .Wrap();

// Style is a record: build it once, vary it with `with`, and give it to any cell.
Style heading = new() { Bold = true, FontSize = 14, Background = "#DDEBF7" };

Cell title = Cell.Of("Report").WithStyle(heading);
Cell subtitle = Cell.Of("2026").WithStyle(heading with { FontSize = 12 });

Cell formula = Cell.FromFormula("=SUM(B2:B9)");                      // calculated by Excel, or by Workbook.RecalculateAsync
Cell cached = Cell.FromFormula("SUM(B2:B9)", CellValue.Number(99));   // with the result that programs that do not calculate show

Console.WriteLine($"{styled.Style.Bold} {styled.Style.NumberFormat} {plain.Style.IsDefault} {Style.Default == plain.Style}");
Console.WriteLine($"{formula.Formula} {cached.Value} {Cell.Empty.IsEmpty} {title.Kind} {subtitle.Style.FontSize}");

if (styled.TryGetNumber(out double value) == true)
{
    Console.WriteLine(value);
}
```

## 10. Addresses and ranges

Everything is 0-based: `row[0]` is column A and `sheet[1, 2]` is the cell Excel calls **C2**.
`sheet["C2"]`, `CellAddress.Parse` and `CellRange.Parse` take Excel's notation. Error messages
give both: "cell C2 (row 1, column 2)".

<!-- example: addresses -->
```csharp
CellAddress c2 = new(1, 2);                            // row 1, column 2: the cell Excel calls C2
Console.WriteLine(c2);                                 // C2

if (CellAddress.Parse("$AA$10").IsSuccess(out CellAddress parsed) == true)
{
    Console.WriteLine($"row {parsed.Row}, column {parsed.Column}");   // row 9, column 26
}

bool valid = CellAddress.TryParse("XFE1", out _);      // false: past the last column
string name = CellAddress.ColumnName(27);              // AB

if (CellAddress.TryParseColumn("AB", out int column) == true)
{
    Console.WriteLine($"{valid} {name} {column} {CellAddress.MaxRows} x {CellAddress.MaxColumns}");   // False AB 27 1048576 x 16384
}

CellRange range = new(1, 1, 9, 3);                     // B2:D10

if (CellRange.TryParse("D10:B2", out CellRange same) == true)   // corners in any order
{
    Console.WriteLine($"{range} {range == same} {range.RowCount}x{range.ColumnCount} {range.Contains(c2)} {range.First}-{range.Last}");
}
```

## 11. Create a workbook in memory

<!-- example: document-create -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Budget").IsFailure(out string? error, out _, out Worksheet? budget) == true)
{
    Console.WriteLine(error);

    return;
}

budget["A1"] = Cell.Of("Month").Bold();
budget["B1"] = Cell.Of("Amount").Bold();

for (int month = 1; month <= 12; month++)
{
    budget[month, 0] = new DateOnly(2026, month, 1);   // row month, column A
    budget[month, 1] = month * 1000;
}

budget["A14"] = Cell.Of("Total").Bold();
budget.SetFormula(13, 1, "SUM(B2:B13)");
budget.SetColumnWidth(0, 14);
budget.FreezePanes(1);
budget.AutoFilter = true;

if (book.AddSheet("Settings").IsSuccess(out Worksheet? settings) == true)
{
    settings["A1"] = 0.25;
    settings.Visibility = SheetVisibility.Hidden;
}

RecalculationReport report = await book.RecalculateAsync();
Console.WriteLine($"{report.Calculated} formulas, total {budget["B14"].Value}");

Result saved = await book.SaveAsync("budget.xlsx");
```

## 12. Edit an existing workbook

When a file is saved, every part the model does not own is copied byte for byte, worksheets are
copied element by element with only the cell data rewritten, and a cell that was not changed is
written from its original XML. Styles that were in the file keep their index, so borders and
theme colours survive even though `Style` does not describe them. The calculation chain is
dropped and Excel is told to recalculate on open.

<!-- example: document-edit -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
{
    Console.WriteLine(error);

    return;
}

if (book.Sheet("Budget").IsFailure(out string? missing, out _, out Worksheet? sheet) == true)
{
    Console.WriteLine(missing);   // NotFound

    return;
}

sheet.SetValue(4, 1, 125_000);                        // B5: the value changes, the cell keeps its style
sheet["C5"] = Cell.FromFormula("B5*1.25").Bold();      // replaces value, formula and style
sheet.Clear(5, 1);                                     // B6: value, formula and style gone

Console.WriteLine($"{sheet.RowCount} rows, {sheet.ColumnCount} columns, A is {sheet.GetColumnWidth(0)} wide, {sheet.FrozenRows} row and {sheet.FrozenColumns} columns frozen, filter {sheet.AutoFilter}");

foreach (Row row in sheet.Rows)
{
    Console.WriteLine($"{row.Index}: {string.Join(" | ", row.Cells.Select(cell => cell.Value.ToString()))}");
}

foreach (Worksheet each in book.Sheets)
{
    Console.WriteLine($"{each.Index} {each.Name} {each.Visibility} in {each.Workbook.Sheets.Count}");
}

if (book.Sheet(0).IsSuccess(out Worksheet? first) == true)
{
    Console.WriteLine(ReferenceEquals(first, sheet));  // True
}

await book.RecalculateAsync();
Result saved = await book.SaveAsync("budget.xlsx");    // saving over the opened file is fine
```

A sheet can be renamed and removed as in Excel. The formulas and defined names that refer to it
follow, in every sheet, and so do the chart series and pivot caches of an opened file; a removed
sheet's references become `#REF!`, and what only it used (drawings, comments, tables) is left out
of the saved file. The formulas of conditional formats and data validations follow too; links to
a cell on the sheet (`Hyperlink.ToCell`) keep the old name, as they do in Excel.

<!-- example: sheets-rename -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

if (book.AddSheet("Notes").IsSuccess(out Worksheet? notes) == true)
{
    notes["A1"] = Cell.FromFormula("Budget!B2*2");
}

Result renamed = sheet.Rename("Budget 2027");        // Conflict when another sheet has the name
Console.WriteLine(notes?["A1"].Formula);              // 'Budget 2027'!B2*2, as Excel renames it

Result removed = book.RemoveSheet("Notes");           // Invalid for the last sheet, or one with a pivot table
await book.SaveAsync("budget.xlsx");                  // formulas on a removed sheet become #REF!
```

## 13. Open from and save to a stream

<!-- example: document-streams -->
```csharp
// A workbook from a stream (an upload, a blob) and back to one (a response, a blob).
Result<Workbook> opened = await Workbook.OpenAsync(input, KalkylLimits.Default);

if (opened.IsSuccess(out Workbook? book) == true)
{
    book.Sheets[0]["A1"] = "Checked";
    await book.SaveAsync(output);   // the stream is left open
}
```

## 14. Calculate formulas

`RecalculateAsync()` calculates the formulas affected by cells set since the last
recalculation, everything that depends on them, and volatile functions (NOW, TODAY, RAND,
INDIRECT, OFFSET). `RecalculationScope.All` calculates every formula. The cells of a circular
reference get 0, as in Excel without iterative calculation, and what depends on them is calculated
from that. They are listed in the report together with unknown functions (which give `#NAME?`) and
formulas that cannot be parsed.

<!-- example: formulas -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

sheet["E1"] = Cell.FromFormula("B14/12");
sheet["E2"] = Cell.FromFormula("E1+E2");               // a circular reference
sheet["E3"] = Cell.FromFormula("NOSUCHFUNCTION(1)");

RecalculationReport changed = await book.RecalculateAsync();                     // what changed, and what depends on it
RecalculationReport all = await book.RecalculateAsync(RecalculationScope.All);  // every formula

Console.WriteLine($"{changed.Calculated} then {all.Calculated} calculated, E1 = {sheet["E1"].Value}");
Console.WriteLine("Circular: " + string.Join(", ", all.CircularReferences));    // Budget!E2
Console.WriteLine("Unknown: " + string.Join(", ", all.UnknownFunctions));       // NOSUCHFUNCTION
Console.WriteLine("Broken: " + string.Join(", ", all.InvalidFormulas));

// A formula that is not in a cell. References without a sheet name are on `sheet`.
Result<CellValue> average = book.Evaluate("AVERAGE(B2:B13)", sheet);
Result<CellValue> fromAnywhere = book.Evaluate("SUM(Budget!B2:B13)*1.25");

// Text read as a number or a date follows Workbook.Culture, which is the machine's unless set.
book.Culture = CultureInfo.GetCultureInfo("en-GB");
Result<CellValue> february = book.Evaluate("MONTH(\"3/2/2013\")");             // 2
Console.WriteLine($"Dates count from 1904: {book.Uses1904Dates}");
```

The engine follows Excel's conversions, comparison rules, error propagation, implicit
intersection, array arithmetic (`SUMPRODUCT((A1:A9>0)*B1:B9)`), defined names, shared formulas,
structured references to Excel tables (`Sales[Amount]`, `Sales[[#This Row],[Qty]]`, `[@Qty]`),
3D references (`SUM(Jan:Mar!B2)` in the functions Excel takes them in: SUM, AVERAGE, COUNT, MAX,
MIN and the like, and VSTACK and HSTACK, which stack the sheets), R1C1 references in INDIRECT
(`INDIRECT("R[-1]C",FALSE)`) and the 1900 and 1904 date systems. Not supported: external workbooks. Text that a formula reads as a number or a date
(`"1,5"*2`, `YEAR("3/2/2013")`) is read in `Workbook.Culture`, the machine's unless you set it;
set it to the culture the workbook was made in to get the results its author saw. ISO dates
(`2026-02-01`) are read in every culture. A number that becomes text (`A1&" kr"`, CONCAT, FIXED,
DOLLAR, ARRAYTOTEXT) is written in that culture too, so `1.5&""` is `1,5` in a Swedish workbook, as in
Excel. The format codes of TEXT are always the English ones.

A formula set with `Cell.FromFormula` is a dynamic array formula, as a formula typed in Excel 365
is: an array result spills into the cells below and to the right, `A1#` is the range it spilled
into, and a cell in the way makes it `#SPILL!`. A function that takes one value and is given a
range or an array is calculated for each item, as in Excel 365: `SUMIFS(B:B,A:A,D1#)` spills one
sum for each value in D1#, and `IF(A1:A9>0,"yes","no")` one answer for each row. A formula read
from a file spills when the file marks it as a dynamic array; an older formula shows one value
(the range is intersected with its row, as Excel does). The functions of Excel 365 are
there: FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, RANDARRAY, VSTACK, HSTACK, TAKE, DROP,
CHOOSECOLS, CHOOSEROWS, TOCOL, TOROW, WRAPROWS, WRAPCOLS, EXPAND, TEXTSPLIT, LET, LAMBDA (also
in a defined name), MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, GROUPBY, PIVOTBY, REGEXTEST,
REGEXEXTRACT, REGEXREPLACE and ARRAYTOTEXT. GROUPBY and PIVOTBY write their labels in English
("Total"), where Excel writes them in its own language. Formulas are saved with the prefixes
Excel needs (`_xlfn.`, `_xlpm.`), and arrays with the marks it uses.

<!-- example: dynamic-arrays -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sheet) == true)
{
    Console.WriteLine(error);

    return;
}

string[] regions = ["East", "West", "East", "North"];

for (int row = 0; row < regions.Length; row++)
{
    sheet[row, 0] = regions[row];
    sheet[row, 1] = (row + 1) * 10;
}

sheet["D1"] = Cell.FromFormula("SORT(UNIQUE(A1:A4))");              // spills into D1:D3
sheet["E1"] = Cell.FromFormula("SUMIFS(B1:B4,A1:A4,D1#)");   // one sum for each region in D1#: E1:E3
sheet["G1"] = Cell.FromFormula("GROUPBY(A1:A4,B1:B4,SUM)");         // a grouped table with a total row
sheet["J1"] = Cell.FromFormula("LET(rate,1.25,total,SUM(B1:B4),total*rate)");
sheet["J2"] = Cell.FromFormula("MAP(B1:B2,LAMBDA(v,v*2))");         // J2:J3
sheet["L1"] = Cell.FromFormula("SEQUENCE(3)");
sheet["L2"] = "in the way";                                         // L1 is #SPILL! while this is here

await book.RecalculateAsync();
Console.WriteLine($"{sheet["D2"].Value} {sheet["E2"].Value} {sheet["H4"].Value} {sheet["L1"].Value}");   // North 40 100 #SPILL!
await book.SaveAsync("sales.xlsx");   // saved as Excel 365 saves dynamic arrays
```

A formula can also be built in C#, so that the compiler checks it. Every function the engine
calculates is a method on `Fx`, with Excel's arguments: a misspelled function, a missing argument,
or text where Excel wants a number (`Fx.Round("x", 0)`) does not compile. `Fx.Ref` writes a
reference, `On(sheet)` puts it on another sheet with the name quoted as Excel needs, and
`Absolute()` and `Spill()` give `$B$2` and `A1#`. The operators are Excel's (`+ - * /`, comparisons,
`&` for text), and a LAMBDA or LET takes a C# lambda. The result is a formula's text, so
`Cell.FromFormula(string)` is still there for formulas written by hand, and the two mix.

<!-- example: fx -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Sales 2026").IsFailure(out string? error, out _, out Worksheet? sales) == true
    || book.AddSheet("Summary").IsFailure(out error, out _, out Worksheet? summary) == true)
{
    Console.WriteLine(error);

    return;
}

string[] regions = ["East", "West", "East", "North"];

for (int row = 0; row < regions.Length; row++)
{
    sales[row, 0] = regions[row];
    sales[row, 1] = (row + 1) * 10;
}

FxReference region = Fx.Ref(sales, "A1:A4");                        // 'Sales 2026'!A1:A4, quoted for you
FxReference amount = Fx.Ref(sales, "B1:B4");

summary["A1"] = Fx.Sort(Fx.Unique(region));                          // SORT(UNIQUE('Sales 2026'!A1:A4))
summary["B1"] = Fx.SumIfs(amount, region, Fx.Ref("A1").Spill());     // SUMIFS(…,A1#): one sum per region
summary["C1"] = Fx.If(Fx.Ref("B1") > 30, "high", "low");
summary["D1"] = Fx.Round(Fx.Sum(amount) * 1.25, 0);
summary["E1"] = Fx.Let(Fx.Sum(amount), total => total / Fx.Count(amount));
summary["F1"] = Fx.Map(amount, value => value * 2);                  // MAP(…,LAMBDA(x_1,x_1*2))
// Fx.Round("x", 0), Fx.If(1, "a", "b") and Fx.Vlookup(…) do not compile

await book.RecalculateAsync();
Console.WriteLine($"{summary["A2"].Value} {summary["B2"].Value} {summary["D1"].Value}");   // North 40 125
Console.WriteLine(summary["B1"].Formula);                            // SUMIFS('Sales 2026'!B1:B4,'Sales 2026'!A1:A4,A1#)
```

## 15. Charts

Column, bar, line, area (each also stacked), pie, doughnut and scatter, with a title, axis
titles, a legend position, alternative text and a colour per series. A series refers to cells on
the chart's sheet or another, and Excel reads them when it opens the file, so the chart follows
later changes. The same methods are on `SheetWriter`, where the series can refer to the sheets
added before the chart's, and `AddPicture` returns nothing, since the stream is never Strict OOXML.

<!-- example: charts -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

// A series is one row or one column of numbers; the categories are its labels (the x values of a scatter chart).
ChartSeries amount = new("Amount", "B2:B13", "A2:A13", "#4472C4");
ChartSeries target = new("Target", "C2:C13", "A2:A13");

Chart columns = new(ChartType.Column)
{
    Title = "Budget 2026",
    Series = [amount, target],
    CategoryAxisTitle = "Month",
    ValueAxisTitle = "kr",
    Legend = LegendPosition.Bottom,
    Description = "Amount and target per month",    // read by screen readers
};

Result added = sheet.AddChart(columns, "F2:M18");     // covers F2:M18
sheet.AddChart(new Chart(ChartType.Bar) { Stacked = true, Series = [amount, target] }, new CellRange(19, 5, 35, 12));
sheet.AddChart(new Chart(ChartType.Line) { Series = [amount], Legend = LegendPosition.None }, "F38:M54");
sheet.AddChart(new Chart(ChartType.Area) { Stacked = true, Series = [amount, target] }, "F56:M72");
sheet.AddChart(new Chart(ChartType.Pie) { Title = "Share per month", Series = [amount] }, "O2:U18");
sheet.AddChart(new Chart(ChartType.Doughnut) { Series = [amount] }, "O20:U36");
sheet.AddChart(new Chart(ChartType.Scatter) { Series = [new ChartSeries("Amount by target", "B2:B13", "C2:C13")] }, "O38:U54");

// Another sheet's cells: name the sheet, in quotes when the name has spaces.
if (book.AddSheet("Summary").IsFailure(out string? taken, out _, out Worksheet? summary) == true)
{
    Console.WriteLine(taken);

    return;
}

Result other = summary.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("Amount", "'Budget'!B2:B13", "Budget!A2:A13")] }, "A1:H16");
Result missing = summary.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries(null, "Nowhere!B2:B13")] }, "A20:H36");

if (missing.IsFailure(out string? reason, out ResultStatus status) == true)
{
    Console.WriteLine($"{status}: {reason}");          // NotFound: there is no sheet Nowhere
}

await book.SaveAsync("budget-charts.xlsx");
```

Formulas written as text are checked when the code compiles, as long as the text is a constant: the
package brings an analyzer that reads the formula in `Cell.FromFormula`, `Worksheet.SetFormula`,
`Workbook.Evaluate` and `ConditionalFormat.WhenFormula`. A function the engine does not know is
warning KALK010 (`'SUMM' is not a function Avig.Kalkyl calculates … did you mean SUM?`; a LAMBDA saved
under a name in the workbook is called the same way, so it is a warning), too few or too many
arguments is error KALK011 (`ROUND takes 2 arguments, not 1`), and a parenthesis, quote or bracket
left open is error KALK012. In Visual Studio and Rider the refactoring **Build the formula with Fx**
turns such a text into the Fx calls that build the same formula, when the result compiles there:
`Cell.FromFormula("=ROUND(SUM(A1:A3)*1.25,0)")` becomes `Cell.FromFormula(Fx.Round(Fx.Sum(Fx.Ref("A1:A3")) * 1.25, 0))`.
Arrays, LET and LAMBDA, and a function given as a value have no such form and are left as they are.

Colours per point, data labels, gradients, axes, fonts and combination charts are in
[21](#21-chart-styling-and-combination-charts). The charts store no copy of the values: a program
that only previews the file, without calculating, may show them empty. Category labels are written as text references, so dates as
categories show as numbers unless the cells have a date format.

## 16. Pictures

PNG, JPEG and GIF, and SVG with `Picture.FromSvg` (see [20](#20-shapes-groups-and-dashboards)).
The format and the size are read from the file's header, without an image library, and the image
is stored exactly as given. A picture can also be see-through (`Transparency`), cast a `Shadow`
and link somewhere (`Link`), and the same picture put on a sheet twice is stored once.

<!-- example: pictures -->
```csharp
Result<Picture> read = await Picture.FromFileAsync("logo.png");   // or Picture.FromBytes(bytes)

if (read.IsFailure(out string? error, out _, out Picture? logo) == true)
{
    Console.WriteLine(error);   // missing, or not a PNG, JPEG or GIF

    return;
}

Console.WriteLine($"{logo.Format}, {logo.Width}x{logo.Height} pixels");
Picture described = logo with { Description = "Company logo" };   // alternative text

if ((await XlsxWriter.CreateAsync("pictures.xlsx")).IsSuccess(out XlsxWriter? writer) == false)
{
    return;
}

await using (writer)
{
    if ((await writer.AddSheetAsync("Sheet1")).IsSuccess(out SheetWriter? sheet) == true)
    {
        sheet.AddPicture(described, "A1");                         // at its own size, 96 pixels to the inch
        sheet.AddPicture(described, new CellAddress(0, 3), 0.5);   // D1, at half size
        sheet.AddPicture(described, "F1:H6");                      // stretched over F1:H6
    }
}
```

## 17. Conditional formatting

Cell comparisons, between, formulas, text that contains, top and bottom N or N %, above and below
average, duplicates and unique values, two- and three-colour scales, data bars and the 17 icon
sets. A rule's `Style` may set bold, italic, underline, font colour, fill and number format;
Excel lets a rule change nothing else, so anything else is an `ArgumentException`. Formulas are
in English with commas, as Excel stores them, and relative to the range's top-left cell. Rules
added to an opened sheet lose to the ones it had, where both apply.

<!-- example: conditional-formatting -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

// A rule's style may set bold, italic, underline, font colour, fill and number format.
Style bad = new() { FontColor = "#9C0006", Background = "#FFC7CE" };

Style good = new() { Bold = true, FontColor = "#006100", Background = "#C6EFCE" };


sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 10_000, good));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenCell(ComparisonOperator.LessThan, "$C$2", bad));   // compared with a formula
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenBetween(4000, 6000, new Style { Italic = true }));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenBetween("$C$2/2", "$C$2", new Style { Underline = true }));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenNotBetween(0, 100_000, bad));
sheet.AddConditionalFormat("A2:C13", ConditionalFormat.WhenFormula("$B2>$C2", new Style { Background = "#FFEB9C" }));   // whole rows
sheet.AddConditionalFormat("D2:D13", ConditionalFormat.WhenTextContains("late", bad));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.Top(3, good));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.Bottom(10, bad, percent: true));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.AboveAverage(new Style { Bold = true }));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.BelowAverage(new Style { NumberFormat = "0.0" }));
sheet.AddConditionalFormat("D2:D13", ConditionalFormat.Duplicates(bad));
sheet.AddConditionalFormat("D2:D13", ConditionalFormat.Unique(good));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.ColorScale("#F8696B", "#63BE7B"));
sheet.AddConditionalFormat("C2:C13", ConditionalFormat.ColorScale("#F8696B", "#FFEB84", "#63BE7B"));
sheet.AddConditionalFormat(new CellRange(1, 1, 12, 1), ConditionalFormat.DataBar("#638EC6"));
sheet.AddConditionalFormat("C2:C13", ConditionalFormat.IconSet(IconSetKind.ThreeTrafficLights));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.IconSet(IconSetKind.FiveRating, reverse: true, showValue: false));

await book.SaveAsync("budget-rules.xlsx");
```

In an opened file, charts and pictures go into the sheet's drawing next to the ones it has, and
rules after its own; what the file had stays as it was. Strict OOXML files get no charts or
pictures: `Worksheet.AddChart` and `AddPicture` return Invalid for them.

## 18. Macros

A VBA project, Excel 4.0 macro sheets and ActiveX controls are never run, but like everything
else the package does not understand they are kept when the file is saved. So opening and saving
a file does not make it safe. `RemoveMacros` drops a VBA project; for macro sheets, ActiveX
controls and the rest, see [19. Active content](#19-active-content).

<!-- example: macros -->
```csharp
if ((await Workbook.OpenAsync("upload.xlsm")).IsSuccess(out Workbook? book) == false)
{
    return;
}

if (book.HasMacros == true)
{
    Result removed = book.RemoveMacros();   // Invalid for macro sheets and ActiveX controls, which cannot be removed

    if (removed.IsFailure(out string? error, out _) == true)
    {
        Console.WriteLine(error);

        return;
    }
}

await book.SaveAsync("clean.xlsx");         // without the VBA project, as an ordinary .xlsx
```

## 19. Active content

Macros are one of the ways a workbook can act on its own. `Workbook.ActiveContent` says which of
them a file has: `Macros` (VBA, Excel 4.0 macro sheets and dialog sheets), `ActiveX`,
`EmbeddedObjects` (OLE objects and packages), `ExternalReferences` (links to other workbooks, DDE
links such as `=cmd|'/c calc'!A0`, and anything else outside the file that Excel fetches by
itself; hyperlinks do not count) and `DataConnections` (connections, query tables and Power
Query). `ExternalReferences` lists the links, with the part each is in; the type,
`OpcExternalRelationship`, is in the namespace `Avig.OpenXml`. `RemoveActiveContent` makes the
next save leave all of it out and write a plain .xlsx that Excel opens without repairing it. A
formula that refers to another workbook keeps the value it last had, a table a query filled
keeps its data, and the button of a form control stays.

<!-- example: active-content -->
```csharp
// A zip file that says two things (KalkylLimits.StrictZip) is refused as damaged.
if ((await Workbook.OpenAsync("upload.xlsx")).IsSuccess(out Workbook? book) == false)
{
    return;
}

if (book.ActiveContent != ActiveContent.None)
{
    Console.WriteLine(book.ActiveContent);   // Macros, ExternalReferences

    foreach (OpcExternalRelationship link in book.ExternalReferences)
    {
        Console.WriteLine($"{link.Kind}: {link.Target}");   // externalLinkPath: file:///\fileserver\share\other.xlsx, ddeLink: cmd|/c calc
    }

    Result removed = book.RemoveActiveContent();   // Invalid for a slicer on a pivot table fed by a connection

    if (removed.IsFailure(out string? error, out _) == true)
    {
        Console.WriteLine(error);

        return;
    }
}

await book.SaveAsync("clean.xlsx");   // no macro sheet, no links; the linked cells keep their last values
```

`XlsxReader.GetActiveContentAsync` and `GetExternalReferencesAsync` give the same answers
without loading the sheets. A pivot table on a connection, and a data model (Power Pivot), go
with their connections: the pivot table's cells keep the values it showed, and the cube
functions (CUBEVALUE …) keep their last values. A chart drawn from another workbook keeps the
values Excel cached for it, as fixed values. `RemoveActiveContent` returns `Invalid`, and changes
nothing, when taking something out would break the workbook: a slicer or a timeline on a pivot
table fed by a connection, or an external reference in a part it does not clean.

## 20. Shapes, groups and dashboards

Rectangles, rounded rectangles, ellipses, triangles, diamonds, hexagons, block arrows, chevrons,
pentagons, lines and text boxes, each with a fill (none, a colour with transparency, or a linear
gradient), an outline (colour, width, dash), an outer and an inner shadow, soft edges, a turn,
text in runs with their own font, and a link to a cell in the workbook or to a web address.
`ShapeGroup` keeps shapes and pictures together as one button with one link. A drawing goes over
a block of cells, or at a place in points with `DrawingBounds`, where it stays when rows and
columns change size, as a dashboard's cards should. The same methods are on `Worksheet`, where
they return a `Result` (`Invalid` for a Strict OOXML file).

<!-- example: dashboard -->
```csharp
if ((await XlsxWriter.CreateAsync("dashboard.xlsx")).IsSuccess(out XlsxWriter? writer) == false)
{
    return;
}

await using (writer)
{
    // A chart refers to sheets written before it, so the data comes first.
    if ((await writer.AddSheetAsync("Data")).IsFailure(out string? error, out _, out SheetWriter? data) == true)
    {
        Console.WriteLine(error);

        return;
    }

    await data.WriteRowAsync(["Done", 0.72]);
    await data.WriteRowAsync(["Left", 0.28]);

    if ((await writer.AddSheetAsync("Dashboard")).IsSuccess(out SheetWriter? sheet) == false)
    {
        return;
    }

    // No gridlines or headers: the shapes are the page. Set before the first row.
    sheet.SetView(new SheetView { ShowGridLines = false, ShowHeaders = false, Zoom = 90, TabColor = "#2384F9" });

    // A card: a rounded rectangle with a gradient, a shadow, two lines of text and a link.
    Shape card = new(ShapeKind.RoundedRectangle)
    {
        Fill = Fill.Gradient("#2384F9", "#605776", angle: 45),
        Outline = Outline.None,
        Shadow = new Shadow(),                        // Excel's "Offset: Bottom Right"
        CornerRadius = 0.12,
        Text = new ShapeText(
        [
            new TextRun("Projects\n", new TextFont { Size = 11, Color = "#E6ECF5" }),
            new TextRun("24", new TextFont { Size = 26, Bold = true, Color = "#FFFFFF" }),
        ])
        {
            Horizontal = TextAlignment.Left,
            MarginLeft = 16,
        },
        Link = Hyperlink.ToCell("Data", "A1") with { Tooltip = "Open the data" },
        Description = "24 projects",
    };

    sheet.AddShape(card, DrawingBounds.FromPoints(190, 20, 235, 95));   // left, top, width, height
    sheet.AddShape(new Shape(ShapeKind.UpArrow) { Fill = Fill.Solid("#8BFFF7"), Outline = Outline.None }, "J3:J5");

    // An SVG icon. Excel 2016 and later draw the SVG; older versions a transparent pixel.
    Result<Picture> icon = Picture.FromSvg("""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3" fill="#8BFFF7"/></svg>"""u8);

    if (icon.IsFailure(out string? invalid, out _, out Picture? svg) == true)
    {
        Console.WriteLine(invalid);   // not an SVG document

        return;
    }

    // A navigation button: shapes and pictures that move, resize and link as one.
    ShapeGroup button = new(
    [
        GroupItem.Of(new Shape(ShapeKind.RoundedRectangle) { Fill = Fill.Solid("#232D45"), Outline = Outline.None }, DrawingBounds.FromPoints(0, 0, 145, 40)),
        GroupItem.Of(svg with { Description = "Data" }, DrawingBounds.FromPoints(12, 9, 22, 22)),
        GroupItem.Of(new Shape(ShapeKind.TextBox) { Text = new ShapeText("Data", new TextFont { Color = "#FFFFFF" }) { Horizontal = TextAlignment.Left } }, DrawingBounds.FromPoints(42, 0, 100, 40)),
    ])
    {
        Link = Hyperlink.ToCell("Data", "A1"),
    };

    sheet.AddGroup(button, DrawingBounds.FromPoints(20, 20, 145, 40));

    // A gauge: a doughnut with a thick ring, a colour per slice, no border or background.
    Chart gauge = new(ChartType.Doughnut)
    {
        Series = [new ChartSeries("Share", "Data!B1:B2", "Data!A1:A2") { PointColors = ["#00C5AE", "#2E3850"], Outline = Outline.None }],
        HoleSize = 75,
        Legend = LegendPosition.None,
        Background = Fill.None,
        Border = Outline.None,
    };

    Result added = sheet.AddChart(gauge, DrawingBounds.FromPoints(440, 20, 160, 160));

    sheet.AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/help"));   // a cell that links
    await sheet.WriteRowAsync([Cell.Of("Help").Underline().FontColor("#0563C1")]);
}
```

What is left unset looks as a shape just inserted in Excel does: the theme's blue with a darker
outline and white text, or for a text box no fill and no outline. A group's items are placed in
the group's own coordinates and scaled so that the box around them fills the group's place. An
SVG is stored the way Excel 2016 stores it, with a raster picture beside it for older versions:
`FromSvg(svg)` uses a transparent pixel, `FromSvg(svg, fallback)` your PNG. The size comes from
the SVG's `width` and `height` or its `viewBox`. Files Excel saved keep their own shapes, groups,
icons and charts byte for byte; new ones are added after them.

## 21. Chart styling and combination charts

Every option is optional, and a chart without them is written as before. Per chart:
`HoleSize` and `FirstSliceAngle` (doughnut and pie), `GapWidth` and `Overlap` (column and bar),
`VaryColors`, `RoundedCorners`, `Background` and `PlotBackground` (`Fill`), `Border`
(`Outline.None` removes it), `Font`, `TitleFont`, `LegendFont`, `DataLabels`, and a `ChartAxis`
each for `CategoryAxis`, `ValueAxis` and `SecondaryValueAxis` (`Visible`, `Gridlines`,
`GridlineOutline`, `Line`, `Minimum`, `Maximum`, `MajorUnit`, `NumberFormat`, `Font`). Per
series: `Type` (column, line and area mix in one chart), `SecondaryAxis`, `Fill`, `Outline` (the
line of a line series), `Shadow`, `PointColors`, `Smooth`, `Marker`, `MarkerSize` and its own
`DataLabels`.

<!-- example: charts-styled -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

// Pick out one month: a colour per point, null for the others.
string?[] highlight = new string?[12];
highlight[7] = "#00C5AE";

Chart chart = new(ChartType.Column)
{
    Title = "Amount and target",
    TitleFont = new TextFont { Size = 12, Bold = true },
    Series =
    [
        new ChartSeries("Amount", "B2:B13", "A2:A13", "#3A4A6B")
        {
            PointColors = highlight,
            DataLabels = new DataLabels { Position = DataLabelPosition.InsideEnd, NumberFormat = "# ##0", Font = new TextFont { Size = 8, Color = "#FFFFFF" } },
        },

        // A combination chart: this series is a smooth dashed line, on a second axis.
        new ChartSeries("Target", "C2:C13", "A2:A13")
        {
            Type = ChartType.Line,
            Smooth = true,
            Marker = MarkerStyle.Circle,
            MarkerSize = 6,
            Outline = new Outline("#E1541C", 2.25) { Dash = LineDash.Dash },
            SecondaryAxis = true,
        },
    ],
    GapWidth = 60,                                    // narrower gaps between the columns
    Background = Fill.Gradient("#FFFFFF", "#EEF3FA"),
    Border = Outline.None,                            // no frame
    Font = new TextFont { Name = "Segoe UI", Size = 9, Color = "#595959" },
    ValueAxis = new ChartAxis { Minimum = 0, MajorUnit = 2000, NumberFormat = "# ##0", Line = Outline.None, GridlineOutline = new Outline("#D9D9D9", 0.5) },
    SecondaryValueAxis = new ChartAxis { Visible = false, Minimum = 0, Maximum = 14000 },
    Legend = LegendPosition.Top,
};

Result added = sheet.AddChart(chart, "F2:N20");
await book.SaveAsync("budget-styled.xlsx");
```

A funnel is a stacked bar chart whose first series has `Fill = Fill.None`; a gauge is a doughnut
with two points, `PointColors` and a large `HoleSize`. Excel repairs a file whose data labels sit
where the chart type does not allow (`OutsideEnd` on a stacked column, any position on a
doughnut), so `AddChart` throws an `ArgumentException` for those; `DataLabels.Position` lists
what each type takes. A lone series with its own point colours gets a legend entry per
category, as Excel shows it; set `Legend = LegendPosition.None` to leave it out.

## 22. Sheet view and cell links

`SheetView` holds what Excel's View tab sets for a sheet: gridlines, row and column headers,
zoom, the tab's colour, the selected cell and right-to-left. On the streaming writer it is
`SetView` before the first row; in the document model `Worksheet.View`, which is read from an
opened file and rewrites only what changes (a view attribute the model does not know, such as
page layout, is kept). `AddHyperlink` makes a cell a link to a cell in the workbook or to a web
address; the cell keeps its value and style, and an opened file keeps its own links.

<!-- example: sheet-view -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

Console.WriteLine(sheet.View.Zoom);   // as the file has it: 100
sheet.View = sheet.View with { ShowGridLines = false, Zoom = 120, TabColor = "#00B050", ActiveCell = new CellAddress(1, 1) };

// A cell that links to another sheet, and one that links to the web. The cells keep their values.
sheet["F1"] = Cell.Of("Go to the summary").Underline().FontColor("#0563C1");
Result linked = sheet.AddHyperlink("F1", Hyperlink.ToCell("Summary", "A1"));
sheet.AddHyperlink(new CellAddress(1, 5), Hyperlink.ToUrl("https://example.com/budget") with { Tooltip = "The budget online" });

await book.SaveAsync("budget-view.xlsx");
```

## 23. Pivot tables and slicers

`AddPivotTable` puts a pivot table on a sheet, over a range with headings in its first row (on
any sheet) or over an Excel table of an opened file: row, column and filter fields, value fields
with Sum, Count, Average, Min or Max and a number format, the compact, outline or tabular layout,
grand totals and a built-in style. The package works the table out as Excel does and writes it
into the sheet's cells, so formulas, GETPIVOTDATA and charts read it before Excel has seen the
file; it also writes the pivot cache with a copy of the source data, and marks it to be
refreshed when Excel opens the file. `AddSlicer` adds a slicer for a field, connected to one or
more pivot tables on the same source, with the items it selects; the tables show only those. The
pivot tables are rendered again from their sources by `RecalculateAsync` and by `SaveAsync`.

<!-- example: pivot-tables -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");   // Data!A1:F49: Year, Month, Region, Product, Sales, Units

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true
    || book.AddSheet("Pivots").IsSuccess(out Worksheet? pivots) == false
    || book.AddSheet("Dashboard").IsSuccess(out Worksheet? dashboard) == false)
{
    return;
}

// Rows, columns, values and filters, as in Excel's PivotTable Fields pane.
PivotTable byMonth = new("SalesByMonth", "Data!A1:F49")
{
    Rows = ["Month"],
    Values = [new PivotValue("Sales") { NumberFormat = "#,##0" }, new PivotValue("Units", PivotAggregation.Average)],
};

PivotTable byRegion = new("SalesByRegion", "Data!A1:F49")
{
    Rows = ["Region"],
    Columns = ["Year"],
    Filters = ["Product"],
    Values = [new PivotValue("Sales", PivotAggregation.Max) { Name = "Best month" }],
    Layout = PivotLayout.Tabular,
    GrandTotalColumn = false,
    Style = "PivotStyleMedium9",
};

Result added = pivots.AddPivotTable(byMonth, "A3");     // Conflict for a name taken, NotFound for a field the source lacks
pivots.AddPivotTable(byRegion, "F3");                  // the Filters area in F3, the table from F5

// A slicer filters the pivot tables it names; Excel shows the buttons and the tables follow a click.
Slicer years = new("Year", ["SalesByMonth", "SalesByRegion"]) { Columns = 2, Selected = ["2026"] };

dashboard.AddSlicer(years, "A1:D4");
dashboard.AddSlicer(new Slicer("Month", ["SalesByMonth", "SalesByRegion"]) { Columns = 6, ShowCaption = false, Style = "SlicerStyleDark1" }, "E1:M4");

// The pivot tables are in the cells, so formulas and charts read them as Excel's would.
dashboard["A6"] = "Sales in January 2026";
dashboard["B6"] = Cell.FromFormula("GETPIVOTDATA(\"Sum of Sales\",Pivots!$A$3,\"Month\",\"Jan\")");
dashboard.AddChart(new Chart(ChartType.Column) { Title = "Sales 2026", Series = [new ChartSeries("Sales", "Pivots!B4:B15", "Pivots!A4:A15")] }, "A8:H24");

await book.RecalculateAsync();
Console.WriteLine(dashboard["B6"].Value);              // 3275
await book.SaveAsync("dashboard.xlsx");
```

The captions are Excel's English ones (Row Labels, Grand Total); Excel puts its own language's in
when it refreshes. Month and day names sort in calendar order, as Excel's custom lists sort them.
GETPIVOTDATA also reads the pivot tables a file had when it was opened, from their cells. Pivot
tables are for the document model only: the streaming writer has written the source rows before
a pivot table could be worked out.

A workbook made in Excel as a template keeps its pivot tables, slicers and pivot caches as they
were. `PivotTables` and `PivotCaches` list them, and `RefreshPivotTablesOnOpen` makes Excel
refresh every cache from its source when it opens the saved file, so the tables show the data the
package put in:

<!-- example: pivot-template -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("template.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Data").IsSuccess(out Worksheet? data) == false)
{
    return;
}

foreach (PivotTableInfo table in book.PivotTables)
{
    Console.WriteLine($"{table.Name} on {table.Sheet}, {table.Location}");   // SalesByMonth on Pivots, A3:B16
}

foreach (PivotCacheInfo cache in book.PivotCaches)
{
    Console.WriteLine($"{cache.Source}: {cache.RecordCount} rows, {string.Join(", ", cache.Fields)}");
}

data.SetValue(1, 4, 125_000);                   // new figures in the source
book.RefreshPivotTablesOnOpen = true;           // Excel refreshes every pivot cache when it opens the file
await book.SaveAsync("dashboard-2027.xlsx");
```

A slicer filters only pivot tables added with `AddPivotTable`, and a new pivot table gets a cache
of its own rather than sharing one the file has. A pivot table on a data connection or the data
model (Power Pivot), calculated fields and items, grouping of dates and numbers, sorting by value,
the Values field on rows, and timelines are not supported; files that have them keep them.

## 24. Excel tables

`Worksheet.AddTable` makes a block of cells an Excel table, as Insert, Table does: a name, the
headings in the first row, filter buttons, a style and, with `Totals`, a totals row under the data
with Excel's SUBTOTAL formulas. Formulas can use the table at once, written as text
(`Orders[Amount]`) or built with `Fx.Table`, and so can a pivot table added after it
(`new PivotTable("ByRegion", "Orders")`). An empty heading becomes Column1, Column2 …, and a
repeated one gets a number, as in Excel. `Workbook.Tables` lists the tables the file had and those
added.

<!-- example: tables -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Orders").IsFailure(out string? error, out _, out Worksheet? orders) == true)
{
    Console.WriteLine(error);

    return;
}

orders["A1"] = "Region";
orders["B1"] = "Amount";
orders["C1"] = "Unit Price";
string[] regions = ["East", "West", "East", "North"];

for (int row = 1; row <= regions.Length; row++)
{
    orders[row, 0] = regions[row - 1];
    orders[row, 1] = row * 10;
    orders[row, 2] = 2.5;
}

Table table = new("Orders") { Style = TableStyle.Medium9 };

table.Totals["Amount"] = TotalsFunction.Sum;            // a totals row under the data: SUBTOTAL(109,Orders[Amount])

if (orders.AddTable(table, "A1:C5").IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);                           // a name taken, an overlap, a heading that is a formula …

    return;
}

FxTable sales = Fx.Table("Orders");
orders["E1"] = Fx.SumIfs(sales["Amount"], sales["Region"], "East");     // SUMIFS(Orders[Amount],Orders[Region],"East")
orders["E2"] = Fx.Sum(sales["Unit Price"] * sales["Amount"]);           // Orders[Unit Price]: escaped as Excel writes it
orders["D2"] = sales.ThisRow("Amount") * 2;                             // Orders[[#This Row],[Amount]], Excel's [@Amount]
orders["F1"] = Cell.FromFormula("=COUNTA(Orders[Region])");             // as text, the same reference

await book.RecalculateAsync();
Console.WriteLine($"{orders["B6"].Value} {orders["E1"].Value} {orders["E2"].Value}");   // 100 40 250

foreach (TableInfo info in book.Tables)
{
    Console.WriteLine($"{info.Name} on {info.Sheet} at {info.Range}: {string.Join(", ", info.Columns)}");   // Orders on Orders at A1:C6: Region, Amount, Unit Price
}

await book.SaveAsync("orders.xlsx");
```

A heading changed after the table was added is read again when the workbook is recalculated or
saved; formulas that named the old heading then give #REF!, as they would in Excel. The table does not
grow when rows are added under it, and it cannot be resized or removed through the API. Tables are
in the document model only, not in `XlsxWriter`.
## 25. Sparklines

`AddSparklines` puts small charts in cells, as Insert, Sparklines does: a line, columns or
win/loss, one per cell, each over a row or a column of the data. A column of cells takes the data's
rows (`B2:M4` into `N2:N4`), a row of cells its columns (`B2:M4` into `B5:M5`), and the data may be on
another sheet (`'Sales 2026'!B2:M4`). Markers, the high, low, first, last and negative points, the
axis, the colours, the line weight, empty cells and the scale of the vertical axis are as on Excel's
Sparkline tab. `SheetWriter.AddSparklines` works the same way, and sparklines a file already has are
kept.

<!-- example: sparklines -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sales) == true)
{
    Console.WriteLine(error);

    return;
}

string[] regions = ["East", "West", "North"];

for (int row = 0; row < regions.Length; row++)
{
    sales[row + 1, 0] = regions[row];

    for (int month = 1; month <= 12; month++)
    {
        sales[row + 1, month] = (row + 1) * 10 + month % 4 - 2;
    }
}

// One line per region in N2:N4, from the twelve months in B2:M4; the highest month in red.
Sparklines trends = new(SparklineType.Line, "B2:M4") { ShowHigh = true, ShowMarkers = true };

// One column chart per month under the table, all on the same scale.
Sparklines months = new(SparklineType.Column, "B2:M4") { MinimumScale = SparklineScale.Group, MaximumScale = SparklineScale.Group };

if (sales.AddSparklines(trends, "N2:N4").IsFailure(out error, out _) == true
    || sales.AddSparklines(months, "B5:M5").IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);   // data that does not pair with the cells, a cell that has one already …

    return;
}

await book.SaveAsync("sales-trends.xlsx");
```

A date axis and right-to-left sparklines are not supported. Renaming a sheet changes the data of
the sparklines that read it; nothing reads sparklines back from a file into the API.
## 26. Rows, columns and notes

Rows get a height (`SetRowHeight`), rows and columns can be hidden, and `GroupRows` and
`GroupColumns` group them as Data, Group does, collapsed or not. `InsertRows`, `DeleteRows`,
`InsertColumns` and `DeleteColumns` move the cells as Excel's Insert and Delete do, and formulas on
every sheet, defined names, tables, merged cells, conditional formats, data validation, links,
sparklines, notes, comments, pictures, charts, shapes and the print settings follow, the file's own
included; an area the new rows fall inside grows, and a reference to a deleted cell becomes
#REF!, as in Excel. `AddNote` puts a note on a cell; `Notes` lists them, the file's included. The
streaming writer has the same row settings in `RowOptions` (`WriteRowAsync(cells, options)`), and
`SetColumnHidden`, `GroupColumns` and `AddNote`.

<!-- example: layout -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Budget").IsFailure(out string? error, out _, out Worksheet? budget) == true)
{
    Console.WriteLine(error);

    return;
}

string[] items = ["Rent", "Power", "Phone", "Travel"];

for (int row = 0; row < items.Length; row++)
{
    budget[row + 1, 0] = items[row];
    budget[row + 1, 1] = (row + 1) * 1000;
}

budget["A6"] = "Total";
budget["B6"] = Fx.Sum(Fx.Ref("B2:B5"));
budget.SetRowHeight(0, 28);                         // points
budget.SetColumnWidth(0, 18);
budget.GroupRows(1, 4, collapsed: true);            // the items fold away under Total, as Data, Group does
budget.SetColumnHidden(2, true);

if (budget.AddNote("B6", new Note("Checked against the ledger") { Author = "Finance" }).IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);                       // a cell has one note

    return;
}

// Insert a row among the items: the cells below move down, and SUM(B2:B5) grows to SUM(B2:B6).
if (budget.InsertRows(4).IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);                       // cells pushed off the sheet, or something that cannot move yet

    return;
}

budget["A5"] = "Insurance";
budget["B5"] = 500;
await book.RecalculateAsync();
Console.WriteLine($"{budget["B7"].Formula} = {budget["B7"].Value}");   // SUM(B2:B6) = 10500
await book.SaveAsync("budget-layout.xlsx");
```

Inserting and deleting refuses (`Invalid`, with the reason) what cannot follow yet: a pivot table
or its data, the data of a chart added with `AddChart`, a deletion that would take every cell a
picture is drawn over, columns inside a table from a file, a file's slicers or legacy array
formulas, and pictures added to a sheet whose drawing came from the file.

## 27. Printing and protection

`PageSetup` is Excel's Page Layout tab: orientation, paper, scaling or fit to pages, margins, a
header and footer in Excel's codes, the print area, rows and columns repeated on every page, and
page breaks. `Protection` protects the sheet as Review, Protect Sheet does, with what the user may
still do and a password Excel accepts (SHA-512, as Excel stores it); cells stay changeable with
`Style.Unlocked` (`Cell.Unlock()`), and `Style.HideFormula` hides a formula. Both work on
`SheetWriter` too (`SetPageSetup`, `Protect`), and an opened file keeps its own until they are set.

<!-- example: printing -->
```csharp
report.PageSetup = new PageSetup
{
    Orientation = PageOrientation.Landscape,
    Paper = PaperSize.A4,
    FitToWidth = 1,                                 // every column on one page wide …
    FitToHeight = 0,                                // … as many pages tall as it takes
    Margins = PageMargins.Narrow,
    PrintArea = "A1:H200",
    RepeatRows = "1:2",                             // the headings on every page
    RowBreaks = [100],                              // a new page at row 101
    Header = new HeaderFooter(Center: HeaderFooter.Text("Sales & costs") + " " + HeaderFooter.SheetName),
    Footer = new HeaderFooter(Right: "Page " + HeaderFooter.PageNumber + " of " + HeaderFooter.PageCount),
};

report["B3"] = Cell.Of(0).Unlock();                // the one cell users may change
report.Protection = new SheetProtection { Password = "change me", FormatColumns = true, Sort = true };

await book.SaveAsync("report.xlsx");
```

## 28. Fitting, merging, sorting and filtering

`AutoFitColumns` makes columns as wide as their widest cell, as double-clicking a column edge does,
measuring each cell as it shows (in its number format, font and size); the streaming writer's
widths come before the rows, so `SheetWriter.FitWidth(text, style)` measures a text for
`SetColumnWidth`. `MergeCells` merges a block (both writers), `UnmergeCells` takes merges away and
`MergedCells` lists them, the file's included. `Sort` sorts the rows of a range by one or more
columns in Excel's order, taking the notes, comments and links of the cells along, the file's too,
while data validation and conditional formats stay on their cells, as in Excel; `Filter` hides the
rows a filter button would hide, by values
(`FilterCriteria.Values`) or one or two comparisons (`FilterCriteria.Where`, with `*` and `?` in
text); `ClearFilters` shows them again. The first filter set here replaces the one an opened file has on
the sheet. A sheet with a table takes no filter of its own (`Conflict`), since the table has one and Excel
refuses a file with both.

<!-- example: sort-filter -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sales) == true)
{
    Console.WriteLine(error);

    return;
}

sales["A1"] = Cell.Of("Region").Bold();
sales["B1"] = Cell.Of("Representative").Bold();
sales["C1"] = Cell.Of("Amount").Bold();
(string Region, string Representative, double Amount)[] rows = [("North", "Ada Lindqvist", 1200), ("South", "Bo Ek", 950), ("North", "Cecilia Öberg-Hansson", 400), ("East", "Dan Berg", 1800)];

for (int row = 0; row < rows.Length; row++)
{
    sales[row + 1, 0] = rows[row].Region;
    sales[row + 1, 1] = rows[row].Representative;
    sales[row + 1, 2] = Cell.Of(rows[row].Amount).NumberFormat("# ##0");
}

// By region A to Z, the largest amount first within a region; blank cells always go last, as in Excel.
Result sorted = sales.Sort("A2:C5", new SortKey(0), new SortKey(2, Descending: true));

sales["A6"] = Cell.Of("Total").Bold();
sales["C6"] = Fx.Sum(Fx.Ref("C2:C5"));
Result merged = sales.MergeCells("A6:B6");          // Invalid when it overlaps cells already merged
await book.RecalculateAsync();

// Show only the rows of 1 000 or more, as a filter button does; the others are hidden.
Result filtered = sales.Filter(2, FilterCriteria.Where(FilterOperator.GreaterThanOrEqual, 1000));
sales.AutoFitColumns();                             // as double-clicking the column edges
await book.SaveAsync("sales.xlsx");
```

The widths come from the fonts' metrics (Calibri, Arial, Times New Roman and Verdana; Calibri for
others), not from Excel, so they can be a few pixels wider than Excel's own. A sort refuses a range
with merged cells or an array formula, as Excel does.

## 29. Copy sheets and ranges

`Workbook.CopySheet` copies a sheet as Move or Copy does: cells, formulas, styles, widths, heights,
merged cells, view, print settings, protection, conditional formats, links, notes, comments,
sparklines, pictures, charts and shapes, and its tables under new names (`Costs` becomes
`Costs_2`, and the copy's formulas with it); names local to the sheet, such as its print area, are
copied for the copy. From an opened file the copy also takes the sheet's own conditional formats,
data validation, links, print settings, and its drawing and tables: pictures, charts (their series
pointing at the copy, as Excel copies them), shapes and the file's tables under new names. `CopyRange`
copies cells to another place on the same or another sheet as Copy and Paste does, with the merged
cells, conditional formats and data validation inside the range.

<!-- example: copy -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? budget) == false)
{
    return;
}

// A copy with everything the sheet has, last in the workbook: Move or Copy, Create a copy.
if (book.CopySheet(budget, "Budget 2028").IsFailure(out error, out _, out Worksheet? next) == true)
{
    Console.WriteLine(error);                       // the name is taken, or the sheet holds a pivot table

    return;
}

// Copy and Paste: relative references move with the cells, absolute ones stay.
Result pasted = next.CopyRange("A1:B4", next, "D1");
next["B2"] = 2600;
await book.RecalculateAsync();
await book.SaveAsync("budget.xlsx");
```

A sheet with a pivot table, a slicer, form controls or embedded objects cannot be copied yet, nor
one with a table a query fills: `CopySheet` says so with `Invalid`.

## 30. CSV files

`ImportCsvAsync` reads a CSV file into a sheet as Excel's From Text/CSV does: quoted fields may hold
the separator, quotes and line breaks, and with `CsvOptions.DetectTypes` (on unless turned off)
numbers, percentages, dates and TRUE/FALSE become values. A field that would lose something as a
number (a leading zero, more than 15 digits) stays text, and a field starting with `=` is never a
formula. `ExportCsvAsync` writes the sheet, with the culture's list separator unless one is given,
UTF-8 with a byte order mark so that Excel reads it, and `EscapeFormulas` against CSV injection.

<!-- example: csv -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Customers").IsFailure(out string? error, out _, out Worksheet? customers) == true)
{
    Console.WriteLine(error);

    return;
}

// The separator is found from the first line; numbers and dates are read in the culture given.
CsvOptions swedish = new() { Culture = CultureInfo.GetCultureInfo("sv-SE") };

if ((await customers.ImportCsvAsync("customers.csv", swedish)).IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);                       // NotFound, or a field longer than a cell holds

    return;
}

Console.WriteLine(customers["C2"].Value);           // 1200.5, a number
Result written = await customers.ExportCsvAsync("customers-copy.csv", new CsvOptions { Delimiter = ',', Culture = CultureInfo.InvariantCulture, EscapeFormulas = true });
```

## 31. Comments

A `Comment` is Excel 365's comment: a thread with replies, an author on each and a resolved state
(`Done`), next to the older notes. `AddComment` works on both writers; `Comments` lists the threads,
the file's included, and a cell has a note or a comment. Excel before 365 shows a thread as a note
with the whole conversation in it, as Excel itself writes it.

<!-- example: comments -->
```csharp
Comment thread = new("Ada Lindqvist", "Does this include the March invoices?")
{
    Replies = [new CommentReply("Bo Ek", "Yes, all of them."), new CommentReply("Ada Lindqvist", "Thanks!")],
};

if (report.AddComment("B5", thread).IsFailure(out string? error, out _) == true)
{
    Console.WriteLine(error);                       // the cell already has a comment or a note

    return;
}

foreach (CommentInfo comment in report.Comments)
{
    Console.WriteLine($"{comment.Cell}: {comment.Comment.Author} – {comment.Comment.Text} ({comment.Comment.Replies.Count} replies)");
}

await book.SaveAsync("report.xlsx");
```

## 32. Passwords

`Workbook.Protection` locks the structure of the workbook (no sheets added, removed, renamed or
moved), as Review, Protect Workbook does; `XlsxWriter.Protection` does it for the streaming writer.
`Workbook.Password` and `XlsxWriter.Password` encrypt the saved file as Excel 365 does (Agile
Encryption: AES-256, SHA-512, 100 000 rounds), so that it cannot be opened without the password;
`OpenAsync(path, password)` opens such a file, and one Excel 2007 or 2010 encrypted (Standard
Encryption), and keeps the password for the next save. Without a password the file gives
`KalkylErrorKind.PasswordProtected`, and a wrong one `Forbidden`. The encryption is Avig.OpenXml's
(`Avig.OpenXml.Encryption`), which Avig.Ord shares.

<!-- example: passwords -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
{
    return;
}

WorkbookProtection structure = new() { Password = "structure" };   // no sheets added, removed or renamed

book.Protection = structure;
book.Password = "open sesame";                      // the file is encrypted: Excel asks for this to open it
await book.SaveAsync("budget-locked.xlsx");

Result<Workbook> locked = await Workbook.OpenAsync("budget-locked.xlsx");
Console.WriteLine(locked.ErrorKind());              // PasswordProtected

Result<Workbook> unlocked = await Workbook.OpenAsync("budget-locked.xlsx", "open sesame");

if (unlocked.IsFailure(out error, out _, out Workbook? again) == true)
{
    Console.WriteLine(error);                       // Forbidden for a wrong password

    return;
}

again.Password = null;                              // saved without a password from now on
```

Encryption works on the whole package, so the streaming writer keeps it in memory until
`CompleteAsync` when it has a password. Files encrypted with RC4 or a certificate are refused with
`Invalid`.

## 33. Data validation

`AddDataValidation` on both writers sets what may be typed into cells in Excel, as on Data,
Data Validation: a drop-down list (`List` with the values, `ListFrom` with a range or a name),
whole numbers, any number, dates, times or text lengths compared with a value or between two
(`Compare`, `Between`, `NotBetween`), or a formula (`Custom`). The messages, the alert and the
drop-down arrow are set with `with`. A rule added to an opened file goes after the file's own, and
both follow rows and columns inserted or deleted, sheets renamed and ranges copied.

<!-- example: data-validation -->
```csharp
sheet.AddDataValidation("B2:B100", DataValidation.List("Open", "Done", "Cancelled"));
sheet.AddDataValidation("C2:C100", DataValidation.ListFrom("Lists!$A$1:$A$20"));     // the values in cells

DataValidation hours = DataValidation.Between(ValidationType.Number, 0, 24) with
{
    InputTitle = "Hours",
    InputMessage = "Hours worked that day, 0–24.",
    ErrorMessage = "A day has 24 hours.",
};

sheet.AddDataValidation("D2:D100", hours);
sheet.AddDataValidation("E2:E100", DataValidation.Compare(ComparisonOperator.GreaterThanOrEqual, new DateOnly(2026, 1, 1)));
sheet.AddDataValidation("F2:F100", DataValidation.Custom("COUNTIF($F$2:$F$100,F2)=1") with
{
    Alert = ValidationAlert.Warning,                // asks instead of refusing
    ErrorMessage = "The id is already used.",
});
```

The rules only check what a person types in Excel: values written here are never checked.

## 34. Rich text

`Cell.FromRichText` writes text in which parts have fonts of their own: bold, italic, underlined,
struck through, superscript, subscript, a colour, a size or a font. What a run leaves out it takes
from the cell's style. The cell's `Value` is the whole text, so formulas and readers that know
nothing of the formatting see ordinary text, and `Cell.RichText` gives the runs, also of a file's
own cells and in the streaming reader (`Row.TryGetRichText`). A run read from a file keeps what the model does not know (a theme colour, the font
family) while its formatting is unchanged, also when the cell is moved, sorted or copied.

<!-- example: rich-text -->
```csharp
RichText total = new(
    new RichTextRun("Total: "),
    new RichTextRun("1 600 kr") { Bold = true, FontColor = "#C00000" },
    new RichTextRun(" (incl. VAT"),
    new RichTextRun("1") { Superscript = true },
    new RichTextRun(")"));

sheet["A1"] = Cell.FromRichText(total).FontSize(14);    // the cell's font is the runs' default

Cell read = sheet["A1"];
Console.WriteLine(read.Value);                           // Total: 1 600 kr (incl. VAT1) – the plain text
Console.WriteLine(read.RichText!.Runs[1].Bold);          // True
```

## 35. Changing tables

A table, the file's own or one added with `AddTable`, changes after it is there. `ResizeTable`
does what Excel's Resize Table does: the range is the whole table, totals row included, the heading
row stays, and a new column takes its heading from its cell. `AddTableRow` puts a row under the
data, above the totals row, with the style of the row above and the formula of a calculated
column; nothing is pushed down, so the row under the table must be empty. `RemoveTable` is
Convert to Range: the cells stay, and formulas and defined names that referred to the table get
its cells, written as Excel writes them (`Orders!$B$2:$B$9`, and `Orders!$B2` for `[@Amount]`).

<!-- example: tables-change -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("orders-template.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Orders").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

foreach ((string customer, double amount) in new[] { ("Ek AB", 1200.0), ("Lind HB", 640.0) })
{
    // A row under the table's data: the totals row moves down, calculated columns get their formula.
    if (sheet.AddTableRow("Orders", [customer, amount]).IsFailure(out error, out _) == true)
    {
        Console.WriteLine(error);                   // Conflict: the row under the table is not empty

        return;
    }
}

sheet["D1"] = "Paid";
sheet.ResizeTable("Orders", "A1:D4");               // one column more; D1 is its heading

sheet.RemoveTable("Old");                           // the cells stay; Old[Amount] becomes Orders!$F$2:$F$9

await book.SaveAsync("orders.xlsx");
```

A table filled by a query cannot be resized here, nor the columns of a table a slicer filters; a
table a pivot table is made from cannot be removed. These give `Invalid`.

## 36. Named styles and themes

`NamedStyle` is a style from Excel's Cell Styles gallery: Title, Heading 1–4, Total, Good, Bad,
Neutral, Input, Output, Calculation, Check Cell, Linked Cell, Note, Warning Text, Explanatory Text,
Percent and the accent styles (`NamedStyle.Accent(3, 40)` is "40% - Accent3"), written as Excel
writes them, borders and all, so that Excel shows them under its own name in every language. A
style of your own is `new NamedStyle(name, style)`. `Cell.Named` or `Style.NamedStyle` gives a cell
one; what the cell's style sets besides wins. In an opened file the file's own style of that name is
used, and `Style.NamedStyle` tells which one a cell has.

Colours can be theme colours (`ThemeColors.Accent1`, `Text2` …) wherever a `Style` takes a colour,
and they change with the theme. `Workbook.Theme` is the file's theme, its twelve colours and two
fonts; setting it (`Theme.Office`, `Theme.Office2023` or one with your colours) writes the theme, and
a new workbook's default font becomes the theme's body font.

<!-- example: named-styles -->
```csharp
book.Theme = Theme.Office2023 with { Accent1 = "#7030A0" };      // the workbook's colours and fonts

sheet["A1"] = Cell.Of("Budget 2026").Named(NamedStyle.Title);
sheet["A3"] = Cell.Of("Costs").Named(NamedStyle.Heading2);
sheet["B4"] = Cell.Of(1200).Named(NamedStyle.Good);
sheet["B5"] = Cell.Of(-300).Named(NamedStyle.Bad);
sheet["B6"] = Cell.Of(900).Named(NamedStyle.Total);

NamedStyle note = new("Fine print", new Style { Italic = true, FontColor = ThemeColors.Accent1 });
sheet["A8"] = Cell.Of("Figures in thousands").Named(note);   // in the gallery under its own name
sheet["A9"] = Cell.Of("Purple").Background(ThemeColors.Accent1).FontColor(ThemeColors.Background1);
```

Charts and colour scales take `#RRGGBB` only. A tinted theme colour read from a file (a lighter
accent) reads as null; the cell keeps it while its style is unchanged.

## 37. Borders and more cell formats

`Style.Border` is a `CellBorder`: a `BorderLine` (style and colour) on each side and a diagonal;
`CellBorder.All` and `Under` are the usual ones, and `Cell.Border` sets one. A style also takes
`Strikethrough`, `DoubleUnderline`, `Indent`, `TextRotation` (−90 to 90 degrees) or `VerticalText`,
`ShrinkToFit`, and a patterned fill (`Pattern`, `PatternColor` over `Background`). They are written as
Excel writes them, and read back from files, the file's borders included.
<!-- example: borders -->
```csharp
sheet["A1"] = Cell.Of("Total").Bold().Border(CellBorder.Under(BorderStyle.DoubleLine));
sheet["B2"] = Cell.Of(1200).Border(CellBorder.All(BorderStyle.Thin, "#808080"));
sheet["C2"] = Cell.Of("Overdue").WithStyle(new Style
{
    Border = new CellBorder { Left = new BorderLine(BorderStyle.Thick, ThemeColors.Accent2) },
    Pattern = CellPattern.LightUp,                  // stripes in PatternColor over Background
    PatternColor = "#C00000",
    Background = "#FFF2CC",
});
sheet["D2"] = Cell.Of("old price").Strikethrough();
sheet["E1"] = Cell.Of("Quarter").WithStyle(new Style { TextRotation = 45 });
sheet["F2"] = Cell.Of("Sub-item").WithStyle(new Style { Indent = 2, ShrinkToFit = true });
```

## 38. Defined names

`Workbook.DefineName` defines a name, or gives one a new formula, for the workbook or a sheet, as
Formulas, Define Name does; `RemoveName` takes it away and `Names` lists them, the file's included.
A name that is not one Excel takes (a cell reference, a space) gives `Invalid`. The names follow rows
and columns inserted and deleted and sheets renamed, as the file's own do.
<!-- example: names -->
```csharp
book.DefineName("VAT", "0.25");
book.DefineName("Sales", "Data!$B$2:$B$13");
book.DefineName("Region", "\"North\"", report);           // local to the sheet

report["A1"] = Cell.FromFormula("SUM(Sales)*(1+VAT)");

foreach (DefinedNameInfo name in book.Names)
{
    Console.WriteLine($"{name.Name} = {name.Formula} ({name.Sheet ?? "workbook"})");
}

book.RemoveName("Region", report);
```

## 39. Listing and removing

`Hyperlinks`, `ConditionalFormats`, `DataValidations`, `Notes` and `Comments` list what a sheet has,
the file's included, where it is now. `RemoveNote`, `RemoveComment` and `RemoveHyperlink` take away
what a cell has; `ClearConditionalFormats` and `ClearDataValidation` take a range's cells out of the
rules, as Excel's Clear Rules from Selected Cells does, a rule keeping its other cells. What the file
had goes from its parts when it is saved, in order with rows and columns inserted and deleted.
<!-- example: remove -->
```csharp
foreach (ConditionalFormatInfo rule in sheet.ConditionalFormats)
{
    Console.WriteLine($"{rule.Type} on {rule.Ranges}");
}

sheet.ClearConditionalFormats("B10:B20");           // the rule keeps B2:B9
sheet.ClearDataValidation("C2:C20");
sheet.RemoveNote("D2");
sheet.RemoveHyperlink("A1");
Console.WriteLine(sheet.RemoveComment("E5").Status); // NotFound
```

## 40. Pictures and charts of a file

`Worksheet.Drawings` lists the pictures, charts, shapes and groups on a sheet, the file's included:
the name Excel's Selection Pane shows, what it is and the cells it is drawn over. `MoveDrawing`
draws one over other cells and `RemoveDrawing` takes it away, the file's or one added with a name.
<!-- example: drawings -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("dashboard.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];

foreach (DrawingInfo drawing in sheet.Drawings)
{
    Console.WriteLine($"{drawing.Name}: {drawing.Kind} over {drawing.Area}");
}

string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;
sheet.MoveDrawing(chart, "J2:P20");
sheet.RemoveDrawing("Old logo");
await book.SaveAsync("dashboard.xlsx");
```

## 41. Pictures in cells

`Cell.FromPicture` places a picture in a cell, as Excel 365's Place in Cell does: it fits the cell and
moves, sorts and filters with it. Both writers write it as Excel does, as a rich value; formulas that
refer to the cell see `#VALUE!`, as Excel stores it. An opened file's own pictures in cells are read, and
new ones go beside them and its dynamic arrays; a file with other rich values (data types) takes none:
saving throws, and `AddPicture` is the way there.
<!-- example: cell-pictures -->
```csharp
sheet["A1"] = "Product";
sheet["B1"] = "Picture";
sheet["A2"] = "Chair";
sheet["B2"] = Cell.FromPicture(logo);               // Place in Cell: sized to the cell, sorts with it
```

## 42. Find and replace

`FindAll`, `Find` and `Replace` do what Excel's Find and Replace does, on a sheet or the whole
workbook, with its options in `FindOptions`: where to look (`Formulas`, `Values`, `Notes`, `Comments`),
`MatchCase`, `MatchEntireCell`, the `Order` (by rows or by columns) and a `Range`. The text takes
Excel's wildcards. In formulas the search sees the file's English form (`SUM`, commas), not the language
Excel runs in; a constant is replaced in the text it was entered as and read again, so that a number
stays a number, but text never becomes a formula. A replacement that would break a formula changes
nothing and is `Invalid`.
<!-- example: find-replace -->
```csharp
// Excel's wildcards: * any characters, ? one, ~ before either to find it as itself.
const string Outdated = "*(old)";

foreach (CellAddress cell in sheet.FindAll(Outdated, new FindOptions { MatchEntireCell = true }))
{
    Console.WriteLine(cell);                         // A2, A3
}

sheet.Replace(" (old)", "");                         // text in the cells, and in formulas
book.Replace("Rates!", "Prices2027!");               // every sheet; Invalid if a formula would break

Result<CellAddress> total = sheet.Find("Total", new FindOptions { LookIn = FindIn.Values, MatchCase = true });
```

## 43. Checkboxes in cells

`Cell.Checkbox()` (or `Style.Checkbox`) shows the cell as Excel 365's checkbox: ticked for TRUE, empty
for FALSE, and a click changes the value, so formulas can count the ticks. Both writers write it, the
readers read it, and an opened file's own checkboxes are kept. Older Excel shows TRUE and FALSE.
<!-- example: checkboxes -->
```csharp
sheet["A1"] = "Task";
sheet["B1"] = "Done";
sheet["A2"] = "Order chairs";
sheet["B2"] = Cell.Of(true).Checkbox();             // ticked; a click in Excel 365 changes it
sheet["A3"] = "Book the room";
sheet["B3"] = Cell.Of(false).Checkbox();
sheet["C1"] = Cell.FromFormula("COUNTIF(B2:B3,TRUE)");
```

## 44. Typed lists in a workbook

The `[KalkylRow]` types of scenario 1 also go into the document model: `Write` puts a header and the
items anywhere on a sheet, `WriteTable` makes an Excel table of them, `Append` adds rows under the
header a sheet has (matched by name, so the columns may be in any order), and `Read` and `ReadTable`
read them back, each row a `Result` as in `ReadAsync`. Formula cells give their last calculated values.
<!-- example: typed-document -->
```csharp
// A header and one row per item, anywhere on a sheet, or as an Excel table.
sheet.Write(LoadCustomers());
report.WriteTable(LoadCustomers(), new Table("Customers"), new CellAddress(3, 1));

// More rows under the header the sheet has, matched by name.
sheet.Append([new Customer { Name = "Grace", Balance = 3m }]);

foreach (Result<Customer> row in sheet.Read<Customer>())
{
    if (row.IsSuccess(out Customer? customer) == true)
    {
        Console.WriteLine(customer.Name);
    }
}

IReadOnlyList<Result<Customer>> fromTable = book.ReadTable<Customer>("Customers");
```

## 45. Changing the charts of a file

`ReadChart` tells what a chart of an opened file is now (title, types, series), and `SetChartTitle`,
`SetChartSeries`, `RemoveChartSeries` and `SetChartType` change it where it is, keeping its look: the
fonts, colours, axes and legend Excel gave it. The changes follow rows and columns inserted or deleted
after them. Column, bar, line, area, pie and doughnut charts change type among themselves (see
scenario 50 for combinations and 3D); for anything else, remove the chart and add a new one.
<!-- example: chart-edit -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];
string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;

if (sheet.ReadChart(chart).IsSuccess(out ChartDetails? details) == true)
{
    Console.WriteLine($"{details.Title}: {details.Types[0]}, values {details.Series[0].Values}");
}

// The chart keeps its look: only what is set changes.
sheet.SetChartTitle(chart, "Sales 2026");
sheet.SetChartSeries(chart, 0, new ChartSeries("2026", "C2:C13", "A2:A13"));
sheet.SetChartType(chart, ChartType.Line);           // column, bar, line, area, pie, doughnut
await book.SaveAsync("sales.xlsx");
```

## 46. Tracing formulas and keeping only values

`Precedents` gives the ranges a cell's formula reads and `Dependents` the formulas that read a cell, as
Excel's Trace Precedents and Trace Dependents; with `direct: false` they go on level by level, and they
cross to other sheets, which Excel only points at. `ConvertToValues` on a range, a sheet or the workbook
replaces formulas by the values they last had, as Paste Values over the same cells; a dynamic array
becomes its values in every cell it spilled into.
<!-- example: trace-values -->
```csharp
foreach (SheetRange range in budget.Precedents("B6", direct: false))
{
    Console.WriteLine(range);                         // Budget!B4, then Budget!B2:B3
}

foreach (FoundCell cell in budget.Dependents("B2", direct: false))
{
    Console.WriteLine($"{cell.Sheet.Name}!{cell.Cell}");  // B4, B6
}

// A copy to send on: the numbers stay, the formulas go (Paste Values).
int replaced = book.ConvertToValues();
await book.SaveAsync("budget-values.xlsx");
```

## 47. AutoFill and subtotals

`AutoFill` does what dragging the fill handle does: numbers continue their straight line, dates go on by
days, months or years, `Item 1` counts on, day and month names go round their list in the language of
`Workbook.Culture`, and formulas move; each column's examples are split into runs as Excel splits them.
`Subtotal` is Data, Subtotal: a row under (or above) each group with `SUBTOTAL` formulas and the group's
name in bold, a grand total, and two levels of outline; `RemoveSubtotals` takes them away again. The
labels are Excel's, in Swedish or English.
<!-- example: fill-subtotal -->
```csharp
sheet["A1"] = "Month";
sheet["B1"] = "Region";
sheet["C1"] = "Sales";
sheet["A2"] = "Jan";                                  // Jan, Feb, Mar … in Workbook.Culture's language
sheet["C2"] = 100;
sheet["C3"] = 120;
sheet.AutoFill("A2", "A2:A7");
sheet.AutoFill("C2:C3", "C2:C7");                     // 100, 120, 140 … the straight line through them
sheet["B2"] = "North";
sheet.AutoFill("B2", "B2:B4");                        // text without a number is copied
sheet["B5"] = "South";
sheet.AutoFill("B5", "B5:B7");

// Data, Subtotal: a total under each region, a grand total, and the outline to fold them.
Result<int> added = sheet.Subtotal("A1:C7", groupBy: 1, SubtotalFunction.Sum, totalColumns: [2]);
```

## 48. Goal Seek and iterative calculation

`GoalSeekAsync` finds the value of a cell that makes a formula give a goal, as What-If Analysis, Goal
Seek, recalculating as it tries. `Workbook.Iteration` turns on iterative calculation, which is read from
and saved in the file: the formulas of a circular reference are calculated in rounds, from their last
values, until they change by less than `MaxChange` or `MaxIterations` rounds are done, as in Excel. The
new functions `TRIMRANGE` and `PERCENTOF` are calculated, trim references such as `SUM(B:.B)` take the used
part of a range, and `IMAGE` is checked and shows `#VALUE!` until Excel fetches its picture.
<!-- example: goal-seek -->
```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Loan").IsFailure(out _, out _, out Worksheet? loan) == true)
{
    return;
}

loan["B1"] = 0.05;                                   // the yearly rate
loan["B2"] = Cell.FromFormula("PMT(B1/12,360,-200000)");

// What rate gives a payment of 1 200 a month? The rate stays in B1.
if ((await loan.GoalSeekAsync("B2", 1200, "B1")).IsSuccess(out double rate) == true)
{
    Console.WriteLine($"{rate:P2}");                  // 6.01 %
}

// A circle (fee = 2 % of the total, which includes the fee) settles with iterative calculation.
book.Iteration = new IterativeCalculation(MaxIterations: 100, MaxChange: 0.001);
loan["D1"] = 1000;
loan["D2"] = Cell.FromFormula("D3*0.02");
loan["D3"] = Cell.FromFormula("D1+D2");
await book.RecalculateAsync();                        // D3 is 1020.41
```

## 49. Changing the rules and pivot tables of a file

The conditional formats and data validations of an opened file change where they are, by their place
in `ConditionalFormats` and `DataValidations`: `SetConditionalFormatRange`, `SetConditionalFormatFormulas`
and `RemoveConditionalFormat`, and the same for validations, keeping everything else the rule has (a data
bar keeps its newer settings). `ReadPivotTable` gives a pivot table, the file's too, as a `PivotTable`,
and `ReplacePivotTable` puts a changed one in its place, drawn into the cells at once.
<!-- example: rules-pivots -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];

// The file's own rules, by their place in the lists, keep what they do not change.
sheet.SetConditionalFormatFormulas(0, "20");
sheet.SetConditionalFormatRange(0, "C2:C100");
sheet.SetDataValidationFormulas(0, "\"Yes,No,Maybe\"");

// A pivot table as a PivotTable: move a field, and draw it again in its place.
if (book.ReadPivotTable("ByRegion").IsSuccess(out PivotTable? pivot) == true)
{
    book.ReplacePivotTable("ByRegion", pivot with { Rows = ["Item"], Columns = ["Region"] });
}

await book.SaveAsync("sales.xlsx");
```

## 50. Combination charts, pictures in cells of a file and HTML

`SetChartSeriesType` gives one series its own type, which makes a combination chart, and `SetChartType`
now also changes a combination chart, goes between column, bar, line or area and pie or doughnut (the
axes follow), and changes 3D charts among themselves. The pictures an opened file has placed in cells
are `Cell.Picture`, and more can be placed beside them and its dynamic arrays. `ToHtml` gives cells as an
HTML table with inline styles, and `SaveAsHtmlAsync` a whole page.
<!-- example: combo-html -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];
string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;

// Columns with a line: one series gets its own type (Change Series Chart Type).
sheet.SetChartSeriesType(chart, 1, ChartType.Line);

// Pictures placed in cells (logo: a Picture from Picture.FromFileAsync), also in a file whose own
// pictures in cells and dynamic arrays are read.
sheet["A7"] = Cell.FromPicture(logo);

// The cells as an HTML table with inline styles, for a page or an e-mail.
string table = sheet.ToHtml("A1:C5");
await using FileStream page = File.Create("sales.html");
await sheet.SaveAsHtmlAsync(page);
await book.SaveAsync("sales.xlsx");
```

## 51. Changing sparklines and splitting the window

`SparklineGroups` lists the sparkline groups a sheet has, the file's own first, with their settings, cells
and data. `SetSparklines` changes one (colours, type, markers, axis, other data, other cells) and
`RemoveSparklines` takes one away; a group of the file keeps what is not changed, such as its theme
colours. `SplitPanes` splits the window as View, Split does, and `SplitRows` and `SplitColumns` read a
split a file has.
<!-- example: sparklines-panes -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];

// The file's sparkline groups: settings, cells and data.
SparklineGroupInfo trend = sheet.SparklineGroups[0];
Console.WriteLine($"{trend.Sparklines.Type} over {trend.Sparklines.Data} in {trend.Location}");

// Change a group with `with`: colour, high point, other data (the sparklines follow its rows).
sheet.SetSparklines(0, trend.Sparklines with { Color = "#00B050", ShowHigh = true, Data = "B2:G4" });

// Move a group to other cells, or take one away.
sheet.SetSparklines(1, sheet.SparklineGroups[1].Sparklines, "P2:P4");
sheet.RemoveSparklines(1);

// Split the window after two rows and one column (View, Split); FreezePanes unfreezes it.
sheet.SplitPanes(2, 1);
await book.SaveAsync("sales.xlsx");
```

## 52. Document properties

`Workbook.Properties` has what File, Info and the Properties dialog show: title, subject, author, keywords,
comments, category, status, company, manager, the dates and the custom properties. An opened file's own; a new
workbook has none, and empty properties are not written. Only what changed is written back, so the sheet list
Excel keeps in the file and a custom property of a kind Excel cannot make stay. A custom date is local time, as
in Excel: the file holds it in UTC. `XlsxWriter.Properties` and `XlsxReader.GetPropertiesAsync` do the same for
the streaming writer and reader.
<!-- example: document-properties -->
```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

// What File, Info shows: title, author, company, dates.
DocumentProperties properties = book.Properties;
Console.WriteLine($"{properties.Title} by {properties.Author}, saved {properties.Modified:yyyy-MM-dd}");

properties.Title = "Budget 2027";
properties.Company = "Example AB";
properties.Modified = DateTimeOffset.UtcNow;

// Custom properties: text, a number, TRUE or FALSE, or a date.
properties.SetCustom("Version", 3);
properties.SetCustom("Approved", true);
properties.SetCustom("Due", new DateTime(2027, 1, 31));
properties.RemoveCustom("Department");

// Only what changed is written; the rest of the file's properties stays.
await book.SaveAsync("budget.xlsx");

// The streaming reader and writer have them too.
Result<XlsxReader> reading = await XlsxReader.OpenAsync("budget.xlsx");

if (reading.IsSuccess(out XlsxReader? reader) == true)
{
    await using (reader)
    {
        DocumentProperties read = await reader.GetPropertiesAsync();
        Console.WriteLine(string.Join(", ", read.Custom.Select(custom => custom.Name)));
    }
}
```

## The API at a glance

| Type | What it is | Scenario |
| --- | --- | --- |
| `Xlsx` | `WriteAsync(path, items, sheetName)` and `ReadAsync<T>(path, sheetName)`: a typed list as a whole file. | 1 |
| `KalkylRowAttribute`, `KalkylColumnAttribute`, `KalkylIgnoreAttribute` | `[KalkylRow]`, `[KalkylColumn("Header", Order, NumberFormat, Width)]`, `[KalkylIgnore]`. | 1 |
| `KalkylMapping` | The extension methods `SheetWriter.WriteAsync(items)` and `SheetReader.ReadAsync<T>()`. | 2 |
| `IKalkylRow<T>`, `KalkylMap<T>`, `KalkylColumnInfo` | Implemented by the generator: `T.KalkylMap` has `Columns`, `ToCells(item)` and `FromRow(row)`. Generic code can ask for `where T : IKalkylRow<T>`. | 3 |
| `KalkylCells`, `MappedRow` | Used by the generated code; hidden from IntelliSense. | — |
| `XlsxWriter`, `SheetWriter` | Streaming writer: `CreateAsync(path)` or `(stream, leaveOpen)`, `SharedStrings`, `Password`, `AddSheetAsync`, `CompleteAsync` (or `await using`); per sheet `SetColumnWidth`, `FreezePanes`, `SetView`, `EnableAutoFilter`, `WriteRowAsync`, `RowCount`, `IsFinished`, and `AddChart`, `AddPicture`, `AddShape`, `AddGroup`, `AddHyperlink`, `AddConditionalFormat`. | 4, 5, 20 |
| `XlsxReader`, `SheetReader`, `SheetInfo`, `SheetVisibility` | Streaming reader: `OpenAsync(path or stream, limits)`, `Sheets` (`Name`, `Index`, `Visibility`: `Visible`, `Hidden`, `VeryHidden`), `Sheet(name or index)`, `ReadRowsAsync`, `Uses1904Dates`. | 6 |
| `Row` | One row: `Index`, `Cells`, `ColumnCount`, `IsEmpty`, `row[column]`, `TryGetText`, `TryGetRichText`, `TryGetNumber`, `TryGetBool`, `TryGetDate`. | 6 |
| `KalkylLimits` | `Default`, `Unlimited` and `with { MaxUncompressedBytes, MaxCells, MaxSharedStrings, MaxArrayCells, StrictZip }`. | 7 |
| `KalkylError`, `KalkylErrorKind` | `ErrorKind()` on a result or exception: `NotFound`, `NotXlsx`, `Damaged`, `TooLarge`, `Inaccessible`, `PasswordProtected`, `Unknown`. | 7, 32 |
| `CellValue`, `CellKind` | A value: `Text`, `Number`, `Bool`, `Date`, `Error` or `Empty`, with `TryGet…`. | 8 |
| `Cell`, `Style`, `HorizontalAlignment`, `VerticalAlignment` | A value with a formula and a style. `Style` has `Bold`, `Italic`, `Underline`, `FontColor`, `FontSize`, `FontName`, `Background`, `NumberFormat`, `Horizontal` (`General`, `Left`, `Center`, `Right`, `Justify`), `Vertical` (`Bottom`, `Center`, `Top`) and `WrapText`. | 9 |
| `CellAddress`, `CellRange` | A cell and a block of cells, 0-based, with Excel's notation in `Parse` and `ToString`. | 10 |
| `Workbook`, `Worksheet` | The document model: `Create`, `OpenAsync`, `AddSheet`, `CopySheet`, `RemoveSheet`, `Sheet`, `Sheets`, `SaveAsync`; per sheet `Rename`, `sheet[row, column]`, `sheet["C2"]`, `SetValue`, `SetFormula`, `Clear`, `Rows`, `RowCount`, `ColumnCount`, widths, panes, `View`, `AutoFilter` and `Visibility`, and the same `Add…` methods as `SheetWriter`. | 11–13, 22 |
| `Fx`, `FxValue`, `FxNumber`, `FxText`, `FxLogical`, `FxReference`, `FxAny`, `FxLambda` | Formulas built in C#: a method for each of the 409 functions (`Fx.Sum`, `Fx.SumIfs`, `Fx.XLookup` …), `Fx.Ref("B2:B9")` with `On`, `Absolute`, `Spill`, Excel's operators, `Fx.Lambda` and `Fx.Let` with C# lambdas, `FxLambda.Sum` for GROUPBY; `Cell.FromFormula(FxValue)`, `Workbook.Evaluate(FxValue)`, `ConditionalFormat.WhenFormula(FxLogical, …)`. | 14 |
| KALK010, KALK011, KALK012, Build the formula with Fx | The analyzer and the refactoring that ship with the package: formulas written as constant text are checked against the functions the engine knows and their numbers of arguments, and can be turned into Fx. | 14 |
| `RecalculationScope`, `RecalculationReport` | `RecalculateAsync(Changed or All)` and what it found; `Workbook.Evaluate`, `Culture`, `Uses1904Dates`, `Limits`. | 14 |
| `Chart`, `ChartSeries`, `ChartType`, `LegendPosition` | `AddChart` on both writers, over cells or at `DrawingBounds`. Per chart `Title`, `Stacked`, axis titles, `Legend` (`None`, `Right`, `Bottom`, `Top`, `Left`), `HoleSize`, `FirstSliceAngle`, `GapWidth`, `Overlap`, `VaryColors`, `RoundedCorners`, `Background`, `PlotBackground`, `Border`, fonts and axes; per series `Type` (combination charts), `SecondaryAxis`, `Fill`, `Outline`, `Shadow`, `PointColors`, `Smooth`, `Marker`, `MarkerSize` and `DataLabels`. | 15, 21 |
| `ChartAxis`, `DataLabels`, `DataLabelPosition`, `MarkerStyle` (Avig.OpenXml.Drawing) | Chart styling: axes (`Visible`, `Gridlines`, `Minimum`, `Maximum`, `MajorUnit`, `NumberFormat`, `Font`), labels (`ShowValue`, `ShowPercent`, `ShowCategory`, `ShowSeriesName`, `Position`, `NumberFormat`, `Font`), markers (`None`, `Circle`, `Square`, `Diamond`, `Triangle`, `X`, `Star`, `Dash`, `Dot`, `Plus`). | 21 |
| `Picture`, `PictureFormat` (Avig.OpenXml.Drawing) | `FromFileAsync`, `FromBytes`, `FromSvg`, `Format` (`Png`, `Jpeg`, `Gif`, `Svg`), `Width`, `Height`, `Description`, `Link`, `Transparency`, `Shadow`; `AddPicture` on both writers. | 16, 20 |
| `Shape`, `ShapeKind`, `ShapeText`, `TextRun`, `TextFont`, `TextAlignment`, `TextAnchor` (Avig.OpenXml.Drawing) | A shape: `Kind` (`Rectangle`, `RoundedRectangle`, `Ellipse`, `Triangle`, `Diamond`, `Hexagon`, `RightArrow`, `LeftArrow`, `UpArrow`, `DownArrow`, `Chevron`, `Pentagon`, `Line`, `TextBox`), or any other preset with `Shape.FromPreset("star5")`, `CornerRadius`, `Fill`, `Outline`, `Shadow`, `InnerShadow`, `SoftEdges`, `Text` (runs, `Horizontal`, `Vertical`, `Wrap`, margins), `Rotation`, flips, `Link`, `Name`, `Description`. `TextFont` also styles chart text. | 20 |
| `ShapeGroup`, `GroupItem`, `DrawingBounds` (Avig.OpenXml.Drawing) | Shapes and pictures as one (`Items`, `Link`); a place on the sheet in points, EMU or `Length` (`FromPoints`, `FromEmu`). | 20 |
| `Fill`, `GradientStop`, `FillPattern`, `Outline`, `LineDash`, `Shadow` (Avig.OpenXml.Drawing) | `Fill.None`, `Solid(color, transparency)`, `Gradient(angle, stops)` or `Gradient(from, to, angle)`, `Pattern(pattern, foreground, background)`, `Picture(picture)` (shapes only); `Outline(color, width)` with `Dash` and `Transparency`, `Outline.None`; `Shadow` with `Color`, `Transparency`, `Blur`, `Distance`, `Angle`. For shapes and charts. | 20, 21 |
| `Hyperlink` (Avig.OpenXml.Drawing), `HyperlinkExtensions` | `Hyperlink.ToCell(sheet, cell)` (from Avig.Kalkyl) or `ToUrl(url)`, with `Tooltip`: on a shape, a group, a picture, or a cell with `AddHyperlink`. | 20, 22 |
| `SheetView` | `ShowGridLines`, `ShowHeaders`, `Zoom`, `TabColor`, `ActiveCell`, `RightToLeft`; `SetView` on the streaming writer, `Worksheet.View`. Frozen and split panes: `Worksheet.FreezePanes`, `FrozenRows`, `FrozenColumns`, `SplitPanes`, `SplitRows`, `SplitColumns`. | 22, 51 |
| `ConditionalFormat`, `ComparisonOperator`, `IconSetKind` | `AddConditionalFormat` on both writers. Comparisons `Equal`, `NotEqual`, `GreaterThan`, `GreaterThanOrEqual`, `LessThan`, `LessThanOrEqual`; 17 icon sets from `ThreeArrows` to `FiveQuarters`. | 17 |
| `Workbook.HasMacros`, `RemoveMacros` | Find and drop a VBA project. | 18 |
| `ActiveContent`, `Workbook.ActiveContent`, `ExternalReferences`, `RemoveActiveContent` | What can act on its own (`Macros`, `ActiveX`, `EmbeddedObjects`, `ExternalReferences`, `DataConnections`), the external links as `OpcExternalRelationship` (`SourcePart`, `Kind`, `Target`), and a save without any of it. `XlsxReader.GetActiveContentAsync` and `GetExternalReferencesAsync` on the streaming reader. | 19 |
| `PivotTable`, `PivotValue`, `PivotAggregation`, `PivotLayout` | `Worksheet.AddPivotTable(table, topLeft)`: `Rows`, `Columns`, `Filters`, `Values` (`Sum`, `Count`, `Average`, `Min`, `Max`, with `Name` and `NumberFormat`), `Layout` (`Compact`, `Outline`, `Tabular`), `GrandTotalRow`, `GrandTotalColumn`, `Style`. Document model only. | 23 |
| `Slicer` | `Worksheet.AddSlicer(slicer, area)`: `Field`, `PivotTables`, `Selected`, `Caption`, `ShowCaption`, `Style`, `Columns`, `ItemHeight`, `Name`. | 23 |
| `PivotTableInfo`, `PivotCacheInfo` | `Workbook.PivotTables` and `PivotCaches`: what the workbook has (`Name`, `Sheet`, `Location`, `CacheId`; `Source`, `Fields`, `RecordCount`, `RefreshOnLoad`); `RefreshPivotTablesOnOpen`. | 23 |
| `Table`, `TableStyle`, `TotalsFunction`, `TableInfo`, `FxTable` | `Worksheet.AddTable(table, range)`: `Style`, `HeaderRow`, `FilterButtons`, `BandedRows`, `BandedColumns`, `FirstColumn`, `LastColumn`, `Totals` (`Sum`, `Average`, `Count`, `CountNumbers`, `Max`, `Min`, `StandardDeviation`, `Variance`), `TotalsLabel`; `Workbook.Tables`; `Fx.Table(name)` with `[column]`, `Columns`, `ThisRow`, `Header`, `Total`, `All`, `Headers`, `Totals`, and `Fx.Name(name)` for defined names. Document model only. | 24 |
| `Sparklines`, `SparklineType`, `SparklineEmptyCells`, `SparklineScale` | `Worksheet.AddSparklines(sparklines, location)` and `SheetWriter.AddSparklines`: `Line`, `Column`, `WinLoss`; `ShowMarkers`, `ShowHigh`, `ShowLow`, `ShowFirst`, `ShowLast`, `ShowNegative`, `ShowAxis`, `ShowHidden`, a colour for each, `LineWeight`, `EmptyCells`, `MinimumScale`/`MaximumScale`, `Minimum`/`Maximum`. `Worksheet.SparklineGroups` (`SparklineGroupInfo` with `Sparklines`, `Cells` as `SparklineCell`, `Location`, `FromFile`), `SetSparklines(index, sparklines)` or `(index, sparklines, location)`, `RemoveSparklines(index)`. | 25, 51 |
| `RowOptions` | `Worksheet.SetRowHeight`, `SetRowHidden`, `SetColumnHidden`, `GroupRows`, `GroupColumns`, `UngroupRows`, `UngroupColumns` and their getters; `InsertRows`, `DeleteRows`, `InsertColumns`, `DeleteColumns`; `SheetWriter.WriteRowAsync(cells, RowOptions)` (`Height`, `Hidden`, `OutlineLevel`, `Collapsed`), `SetColumnHidden`, `GroupColumns`. | 26 |
| `Note`, `NoteInfo` | `Worksheet.AddNote(cell, note)` and `SheetWriter.AddNote`: `Text`, `Author`, `Visible`; `Worksheet.Notes`. | 26 |
| `PageSetup`, `PageOrientation`, `PaperSize`, `PageMargins`, `HeaderFooter` | `Worksheet.PageSetup` and `SheetWriter.SetPageSetup`: `Orientation`, `Paper`, `Scale`, `FitToWidth`, `FitToHeight`, `Margins` (`Normal`, `Wide`, `Narrow`, `FromCentimeters`), `CenterHorizontally`, `CenterVertically`, `PrintGridlines`, `PrintHeadings`, `Header`, `Footer`, `PrintArea`, `RepeatRows`, `RepeatColumns`, `RowBreaks`, `ColumnBreaks`. | 27 |
| `SheetProtection` | `Worksheet.Protection` (and `IsProtected`, which also tells an opened file's own protection) and `SheetWriter.Protect`: `Password` and what the user may do (`FormatCells`, `InsertRows`, `Sort`, `AutoFilter` …, `SelectLockedCells`, `SelectUnlockedCells`); `Style.Unlocked`, `Style.HideFormula`, `Cell.Unlock()`. | 27 |
| `SortKey`, `FilterCriteria`, `FilterOperator` | `Worksheet.Sort(range, keys)` (`Column`, `Descending`), `Filter(column, criteria)` with `FilterCriteria.Values(…)` or `Where(operator, value)` (`Equal`, `NotEqual`, `GreaterThan`, `GreaterThanOrEqual`, `LessThan`, `LessThanOrEqual`), `ClearFilters`; `AutoFitColumns` and `SheetWriter.FitWidth`; `MergeCells`, `UnmergeCells`, `MergedCells` (merging on both writers). | 28 |
| `Workbook.CopySheet`, `Worksheet.CopyRange` | A copy of a sheet, last in the workbook; cells copied to a place on the same or another sheet. | 29 |
| `CsvOptions` | `Worksheet.ImportCsvAsync(path or stream, options)` and `ExportCsvAsync`: `Delimiter`, `Culture`, `DetectTypes`, `Encoding`, `Start`, `EscapeFormulas`. | 30 |
| `Comment`, `CommentReply`, `CommentInfo` | `Worksheet.AddComment(cell, comment)` and `SheetWriter.AddComment`: `Author`, `Text`, `Date`, `Done`, `Replies`; `Worksheet.Comments`. | 31 |
| `WorkbookProtection` | `Workbook.Protection` and `XlsxWriter.Protection`: `Password`, `LockStructure`, `LockWindows`; `Workbook.Password` and `OpenAsync(path or stream, password)` for an encrypted file. | 32 |
| `DocumentProperties`, `CustomProperty` | `Workbook.Properties`, `XlsxWriter.Properties` and `XlsxReader.GetPropertiesAsync`: `Title`, `Subject`, `Author`, `Keywords`, `Description`, `Category`, `Status`, `LastModifiedBy`, `Company`, `Manager`, `HyperlinkBase`, `Created`, `Modified`; `Custom`, `SetCustom(name, value)`, `RemoveCustom`, `TryGetCustom`. | 52 |
| `DataValidation`, `ValidationType`, `ValidationAlert` | `AddDataValidation(range, rule)` on both writers: `List`, `ListFrom`, `Compare`, `Between`, `NotBetween`, `Custom` (`WholeNumber`, `Number`, `Date`, `Time`, `TextLength`); `AllowBlank`, `ShowDropDown`, `ShowInputMessage`, `ShowErrorMessage`, `InputTitle`, `InputMessage`, `ErrorTitle`, `ErrorMessage`, `Alert` (`Stop`, `Warning`, `Information`). | 33 |
| `RichText`, `RichTextRun` | `Cell.FromRichText(text)` and `Cell.RichText`: `Runs`, `Text`; per run `Text`, `Bold`, `Italic`, `Underline`, `Strikethrough`, `Superscript`, `Subscript`, `FontColor`, `FontSize`, `FontName`. | 34 |
| `Worksheet.ResizeTable`, `AddTableRow`, `RemoveTable` | A table's new range (heading and totals rows included), a row under its data, and the table taken away with its cells kept; for the file's tables and those added with `AddTable`. Document model only. | 35 |
| `NamedStyle`, `Theme`, `ThemeColors` | `Cell.Named(style)` and `Style.NamedStyle`: Excel's own styles (`Title`, `Heading1`–`Heading4`, `Total`, `Good`, `Bad`, `Neutral`, `Input`, `Output`, `Calculation`, `CheckCell`, `LinkedCell`, `Note`, `WarningText`, `Explanatory`, `Percent`, `Accent1`–`Accent6`, `Accent(n, percent)`) or `new NamedStyle(name, style)`; `Workbook.Theme` with `Office`, `Office2023`, the twelve colours, `MajorFont`, `MinorFont` and `ColorOf`; theme colours by name in any `Style` colour. | 36 |
| `CellBorder`, `BorderLine`, `BorderStyle`, `CellPattern` | `Style.Border` (`Left`, `Right`, `Top`, `Bottom`, `Diagonal`, `DiagonalUp`, `DiagonalDown`; `CellBorder.All`, `Under`), `Cell.Border`, `Strikethrough`, `DoubleUnderline`, `Indent`, `TextRotation`, `VerticalText`, `ShrinkToFit`, `Pattern` and `PatternColor`. | 37 |
| `DefinedNameInfo` | `Workbook.DefineName(name, formula, scope)`, `RemoveName`, `Names`. | 38 |
| `HyperlinkInfo`, `ConditionalFormatInfo`, `DataValidationInfo` | `Worksheet.Hyperlinks`, `ConditionalFormats`, `DataValidations`; `RemoveNote`, `RemoveComment`, `RemoveHyperlink`, `ClearConditionalFormats`, `ClearDataValidation`. | 39 |
| `DrawingInfo`, `DrawingKind` | `Worksheet.Drawings`, `MoveDrawing(name, area)`, `RemoveDrawing(name)`. | 40 |
| `Cell.FromPicture`, `Cell.Picture` | A picture placed in a cell, on both writers. | 41 |
| `FindOptions`, `FindIn`, `SearchOrder`, `FoundCell` | `Worksheet.FindAll`, `Find`, `Replace` and `Workbook.FindAll`, `Replace`: `LookIn` (`Formulas`, `Values`, `Notes`, `Comments`), `MatchCase`, `MatchEntireCell`, `Order` (`ByRows`, `ByColumns`), `Range`. | 42 |
| `Cell.Checkbox`, `Style.Checkbox` | A checkbox in a cell (Excel 365), on both writers and readers. | 43 |
| `KalkylMapping` (document model) | `Worksheet.Write(items, topLeft)`, `WriteTable(items, table, topLeft)`, `Append(items)`, `Read<T>()`, and `Workbook.ReadTable<T>(name)`. | 44 |
| `ChartDetails`, `ChartSeriesInfo` | `Worksheet.ReadChart(name)`, `SetChartTitle`, `SetChartSeries`, `RemoveChartSeries`, `SetChartType`: the charts of an opened file, changed where they are. | 45 |
| `SheetRange`, `Worksheet.Precedents`, `Dependents`, `ConvertToValues` | Trace Precedents and Dependents (`direct`), and formulas replaced by their values on a range, a sheet or `Workbook.ConvertToValues()`. | 46 |
| `Worksheet.AutoFill`, `Subtotal`, `RemoveSubtotals`, `SubtotalFunction`, `SummaryRowsBelow` | The fill handle, and Data, Subtotal with its outline. | 47 |
| `Worksheet.GoalSeekAsync`, `IterativeCalculation`, `Workbook.Iteration` | Goal Seek, and iterative calculation of circular references (calcPr). | 48 |
| `SetConditionalFormatRange`, `SetConditionalFormatFormulas`, `RemoveConditionalFormat`, `SetDataValidationRange`, `SetDataValidationFormulas`, `RemoveDataValidation`, `ConditionalFormatInfo.Priority`, `Formulas` | The file's own rules (and those added) changed by their place in the lists. | 49 |
| `Workbook.ReadPivotTable`, `ReplacePivotTable` | A pivot table, the file's too, as a `PivotTable`, and a changed one in its place. | 49 |
| `Worksheet.SetChartSeriesType`, `ToHtml`, `SaveAsHtmlAsync` | Combination charts; cells as an HTML table or page. | 50 |

## What goes wrong, and how you hear about it

| Situation | You get |
| --- | --- |
| File or folder missing, sheet not found, a chart series on a sheet that does not exist, a pivot field, table or slicer item that does not exist | `NotFound` |
| No permission | `Forbidden` |
| File locked by another program, sheet name taken, a pivot table name taken or a pivot table over another | `Conflict` |
| Not an .xlsx, an old .xls, password-protected without a password, damaged, bad sheet name, bad cell when mapping, a picture that is not PNG, JPEG or GIF | `Invalid` |
| A wrong password | `Forbidden` |
| A sheet damaged half-way through a stream, a drawing damaged when something is added to it | `InvalidDataException` |
| Calling something in the wrong order, values Excel cannot store, a rule style Excel does not allow | `InvalidOperationException`, `ArgumentException` |
| A file past one of the limits | `Invalid` |
| A formula past the array limit | `#NUM!` in the cell |
| A cancelled or timed-out call | `OperationCanceledException` |

`ErrorKind()` on a `Result`, a `Result<T>` or an exception gives `NotFound`, `NotXlsx` (an .xls,
a CSV), `Damaged`, `TooLarge` (past a `KalkylLimits` value), `Inaccessible` (another program holds
the file), `PasswordProtected` (no password or the wrong one) or `Unknown`.

## Files from outside

Some protections are always on and cannot be turned off:

- XML is read without DTDs, which stops XXE and "billion laughs".
- Rows after 1,048,576 and columns after XFD make the file damaged.
- A formula may be at most 8,192 characters long, as in Excel.
- Parentheses, signs and functions may nest at most 255 levels deep, and functions inside
  functions at most 64, as in Excel. A deeper formula gives `Invalid` and does not overflow
  the stack.
- XML elements may nest at most 100 levels deep. Excel writes about ten.
- A cell holds at most 32,767 characters, and longer text in a file makes the file damaged.
- The zip directory may not have two parts with the same name, a part without a name, or a
  name that climbs out of the package (`..`, `/x`, `C:/x`). An entry that cannot be unpacked
  makes the file damaged when it is opened, not when it is saved. Two sheets may not share a part.
- The zip file must say one thing only (`KalkylLimits.StrictZip`, on by default): its local
  headers as the zip directory has them, and nothing hidden before, between or after the entries.

Macros, ActiveX controls, OLE objects, links to other workbooks, DDE links and data connections
are never run, followed or refreshed, but they are kept when a workbook is saved, as everything
else the package does not understand. Check `Workbook.ActiveContent` for a file from outside, and
call `RemoveActiveContent` before you pass it on (see [19. Active content](#19-active-content)).

The package never reaches the network, starts a process, loads code or deserializes objects,
and it reads and writes only the paths you give it. DDE, external workbooks, `WEBSERVICE`,
`CELL("filename")` and `INFO` give `#NAME?` or `#REF!`. A test checks the source for this.

**Error messages** name the file path you gave, sheet names and the content of the cell that
was wrong. They are for your log, not for the person who uploaded the file.

**Concurrency.** A `Workbook` or `XlsxReader` is not safe to change from several threads at
once; separate instances are independent, also with different limits. The limits hold per file,
so a service that takes uploads should also limit how many files it works on at a time, for
example with a `SemaphoreSlim`. `RecalculateAsync` calculates on a thread-pool thread and holds
it until it is done or cancelled, so give long calculations a `CancellationToken`.

## Building

```powershell
dotnet test Avig.Kalkyl.slnx
./publish.ps1          # tests, packs, checks the package shape, copies to the local feed
./release.ps1 -DryRun
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- all --smoke   # fuzzing, see tools/Avig.Kalkyl.Fuzz
tests/Avig.Kalkyl.Compatibility/download.ps1                            # real workbooks, compared with four other libraries
dotnet test tests/Avig.Kalkyl.Compatibility
tools/Avig.Kalkyl.Fuzz/corpus-check.ps1                                 # every fuzz input in its own process (stack, memory, hangs)
tools/Avig.Kalkyl.Fuzz/schedule-night.ps1                               # libFuzzer every night in Task Scheduler
dotnet run -c Release --project tools/Avig.Kalkyl.Benchmarks -- --filter *   # baseline in docs/benchmarks/baseline.md
dotnet run --project tools/Avig.Kalkyl.ExcelCheck -- C:\temp\excel-check           # files to open in Excel, see docs/excel-checklista.md
dotnet run --project samples/Avig.Kalkyl.Samples                                   # the gallery's workbooks, and their pictures where Excel is installed
tools/Avig.Kalkyl.ExcelCheck/open-in-excel.ps1 artifacts/gallery                     # Excel opens each without repair
```

## Licence

MIT.
