using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Avig.OpenXml;

namespace Avig.Kalkyl.Tests.Readme;

#region example: typed-row-type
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
#endregion

/// <summary>
/// The examples in README.md, run as tests. Each README code block is preceded by
/// <c>&lt;!-- example: name --&gt;</c> and must be exactly the code of <c>#region example: name</c>
/// here; <see cref="Every_README_example_is_code_that_runs_here"/> checks that. The examples use
/// relative paths, so each test runs in a folder of its own, and the collection runs alone,
/// since the current directory belongs to the whole process.
/// </summary>
[Collection(ReadmeGroup.Name)]
public sealed class ReadmeExamples : IDisposable
{
    private readonly string previousDirectory = Environment.CurrentDirectory;
    private readonly string folder = Path.Combine(Path.GetTempPath(), "avig-readme-" + Guid.NewGuid().ToString("N"));

    public ReadmeExamples()
    {
        Directory.CreateDirectory(folder);
        Environment.CurrentDirectory = folder;
    }

    public void Dispose()
    {
        Environment.CurrentDirectory = previousDirectory;
        Directory.Delete(folder, true);
    }

    [Fact]
    public async Task Result_pattern()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: result-pattern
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
        #endregion

        Assert.True(saved);
        Assert.True((await Workbook.OpenAsync("missing.xlsx")).IsFailure(out _, out ResultStatus missing));
        Assert.Equal(ResultStatus.NotFound, missing);
    }

    [Fact]
    public async Task Typed_write_and_read()
    {
        #region example: typed-write-read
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
        #endregion

        Assert.True(written.IsSuccess(out _, out _));
        List<Customer> read = [];

        await foreach (Result<Customer> row in Xlsx.ReadAsync<Customer>("customers.xlsx"))
        {
            Assert.True(row.IsSuccess(out Customer? customer));
            read.Add(customer);
        }

        Assert.Equal(["Ada Lovelace", "Alan Turing"], read.Select(customer => customer.Name));
        Assert.Equal(new DateOnly(2024, 3, 1), read[0].Since);
        Assert.Null(read[1].Since);
        Assert.Equal(CustomerLevel.Gold, read[0].Level);
    }

    [Fact]
    public async Task Typed_lists_in_a_streamed_file()
    {
        #region example: typed-streaming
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
        #endregion

        Assert.Equal(3, await CountRowsAsync("export.xlsx", "Customers"));
        Assert.Equal(3, await CountRowsAsync("export.xlsx", "Stream"));
    }

    [Fact]
    public void Typed_map()
    {
        #region example: typed-map
        KalkylMap<Customer> map = Customer.KalkylMap;

        foreach (KalkylColumnInfo column in map.Columns)
        {
            Console.WriteLine($"{column.Header}: required {column.Required}, format {column.NumberFormat}, width {column.Width}");
        }

        IReadOnlyList<Cell> cells = map.ToCells(new Customer { Name = "Ada", Balance = 10m });
        #endregion

        Assert.Equal(["Name", "Balance", "Since", "Level"], map.Columns.Select(column => column.Header));
        Assert.True(map.Columns[0].Required);
        Assert.False(map.Columns[2].Required);
        Assert.Equal((CellValue)"Ada", cells[0].Value);
    }

    [Fact]
    public async Task Streamed_report()
    {
        #region example: stream-write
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
        #endregion

        Assert.Equal(10_002, await CountRowsAsync("report.xlsx", "Sales"));
    }

    [Fact]
    public async Task Streamed_to_a_stream()
    {
        MemoryStream response = new();
        await WriteToResponseAsync(response);
        response.Position = 0;
        Result<XlsxReader> opened = await XlsxReader.OpenAsync(response, false);

        Assert.True(opened.IsSuccess(out XlsxReader? reader));
        await reader.DisposeAsync();
    }

    [Fact]
    public async Task Streamed_reading()
    {
        await WriteSampleAsync("big.xlsx");

        #region example: stream-read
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
        #endregion
    }

    [Fact]
    public async Task Uploaded_files()
    {
        await WriteSampleAsync("upload.xlsx");

        await using (FileStream file = File.OpenRead("upload.xlsx"))
        {
            Assert.Equal("ok", await HandleUploadAsync(file));
        }

        await using MemoryStream notExcel = new("not a workbook"u8.ToArray());
        Assert.Equal("Upload an .xlsx file.", await HandleUploadAsync(notExcel));
    }

    [Fact]
    public void Values()
    {
        #region example: values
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
        #endregion

        Assert.Equal(CellKind.Date, date.Kind);
        Assert.True(error.TryGetError(out string? errorCode));
        Assert.Equal("#N/A", errorCode);
    }

    [Fact]
    public void Cells_and_styles()
    {
        #region example: styles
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
        #endregion

        Assert.Equal("SUM(B2:B9)", formula.Formula);
        Assert.Equal(12, subtitle.Style.FontSize);
        Assert.True(styled.Style.WrapText);
    }

    [Fact]
    public void Addresses()
    {
        #region example: addresses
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
        #endregion

        Assert.Equal("C2", c2.ToString());
        Assert.Equal(26, parsed.Column);
        Assert.False(valid);
        Assert.Equal("AB", name);
        Assert.Equal(27, column);
        Assert.Equal(range, same);
    }

    [Fact]
    public async Task Creating_a_workbook()
    {
        #region example: document-create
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
        #endregion

        Assert.True(saved.IsSuccess(out _, out _));
        Assert.Equal((CellValue)78000, budget["B14"].Value);
    }

    [Fact]
    public async Task Editing_a_workbook()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: document-edit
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
        #endregion

        Assert.True(saved.IsSuccess(out _, out _));
        Assert.Equal((CellValue)156_250, sheet["C5"].Value);
        Assert.True(sheet["B6"].IsEmpty);
    }

    [Fact]
    public async Task Saving_to_a_stream()
    {
        await CreateBudgetAsync("budget.xlsx");
        await using FileStream input = File.OpenRead("budget.xlsx");
        await using MemoryStream output = new();
        await ToStreamAsync(input, output);

        Assert.True(output.Length > 0);
    }

    [Fact]
    public async Task Formulas()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: formulas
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
        #endregion

        Assert.Contains("Budget!E2", all.CircularReferences);
        Assert.Contains("NOSUCHFUNCTION", all.UnknownFunctions);
        Assert.True(average.IsSuccess(out CellValue value));
        Assert.Equal((CellValue)6500, value);
        Assert.True(fromAnywhere.IsSuccess(out _));
        Assert.True(february.IsSuccess(out CellValue month));
        Assert.Equal((CellValue)2, month);
    }

    [Fact]
    public async Task Dynamic_arrays()
    {
        #region example: dynamic-arrays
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
        #endregion

        Assert.Equal((CellValue)"North", sheet["D2"].Value);
        Assert.Equal((CellValue)40, sheet["E2"].Value);
        Assert.Equal((CellValue)"Total", sheet["G4"].Value);
        Assert.Equal((CellValue)100, sheet["H4"].Value);
        Assert.Equal((CellValue)125, sheet["J1"].Value);
        Assert.Equal((CellValue)40, sheet["J3"].Value);
        Assert.Equal(CellValue.Error("#SPILL!"), sheet["L1"].Value);
    }

    [Fact]
    public async Task Formulas_built_in_csharp()
    {
        #region example: fx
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
        #endregion

        Assert.Equal((CellValue)"North", summary["A2"].Value);
        Assert.Equal((CellValue)40, summary["B2"].Value);
        Assert.Equal((CellValue)"high", summary["C1"].Value);
        Assert.Equal((CellValue)125, summary["D1"].Value);
        Assert.Equal((CellValue)25, summary["E1"].Value);
        Assert.Equal((CellValue)80, summary["F4"].Value);
        Assert.Equal("SUMIFS('Sales 2026'!B1:B4,'Sales 2026'!A1:A4,A1#)", summary["B1"].Formula);
    }

    [Fact]
    public async Task Excel_tables()
    {
        #region example: tables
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
        #endregion

        Assert.Equal((CellValue)100, orders["B6"].Value);
        Assert.Equal((CellValue)"Total", orders["A6"].Value);
        Assert.Equal((CellValue)40, orders["E1"].Value);
        Assert.Equal((CellValue)250, orders["E2"].Value);
        Assert.Equal((CellValue)20, orders["D2"].Value);
        Assert.Equal((CellValue)4, orders["F1"].Value);
        Assert.Equal("A1:C6", book.Tables.Single().Range.ToString());
    }

    [Fact]
    public async Task Sparklines_in_cells()
    {
        #region example: sparklines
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
        #endregion

        Assert.Equal(2, sales.Extras.Sparklines.Count);
        Assert.Equal(12, sales.Extras.Sparklines[1].Items.Count);
    }

    [Fact]
    public async Task Rows_columns_and_notes()
    {
        #region example: layout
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
        #endregion

        Assert.Equal("SUM(B2:B6)", budget["B7"].Formula);
        Assert.Equal((CellValue)10500, budget["B7"].Value);
        Assert.Equal("B7", budget.Notes.Single().Cell.ToString());
    }

    [Fact]
    public async Task Printing_and_protection()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? report));

        #region example: printing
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
        #endregion

        Assert.True(report["B3"].Style.Unlocked);
        Assert.Equal(PaperSize.A4, report.PageSetup!.Paper);
    }

    [Fact]
    public async Task Fitting_merging_sorting_and_filtering()
    {
        #region example: sort-filter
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
        #endregion

        Assert.True(sorted.IsSuccess(out _, out _));
        Assert.True(merged.IsSuccess(out _, out _));
        Assert.True(filtered.IsSuccess(out _, out _));
        Assert.Equal("East|North|North|South", string.Join("|", Enumerable.Range(1, 4).Select(row => sales[row, 0].Value.ToString())));
        Assert.True(sales.IsRowHidden(3));
        Assert.True(sales.GetColumnWidth(1) > 20);
    }

    [Fact]
    public async Task Copying_sheets_and_ranges()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: copy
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
        #endregion

        Assert.True(pasted.IsSuccess(out _, out _));
        Assert.Equal(2, book.Sheets.Count);
        Assert.Equal(next["A1"].Value, next["D1"].Value);
    }

    [Fact]
    public async Task Reading_and_writing_csv()
    {
        await File.WriteAllTextAsync("customers.csv", "Name;Since;Balance\nAda Lindqvist;2024-03-01;1200,50\n\"Ek; Bo\";2025-11-15;-30\n");

        #region example: csv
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
        #endregion

        Assert.True(written.IsSuccess(out _, out _));
        Assert.Equal((CellValue)1200.5, customers["C2"].Value);
        Assert.Equal((CellValue)"Ek; Bo", customers["A3"].Value);
        Assert.True(customers["B2"].TryGetDate(out _));
    }

    [Fact]
    public async Task Comment_threads()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? report));
        report["B5"] = 1600;

        #region example: comments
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
        #endregion

        Assert.Equal(2, report.Comments.Single().Comment.Replies.Count);
    }

    [Fact]
    public async Task Passwords()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: passwords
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
        #endregion

        Assert.Equal(KalkylErrorKind.PasswordProtected, locked.ErrorKind());
        Assert.NotNull(again);
    }

    [Fact]
    public async Task Data_validation()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Hours").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("Lists").IsSuccess(out _));

        #region example: data-validation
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
        #endregion

        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Rich_text()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Invoice").IsSuccess(out Worksheet? sheet));

        #region example: rich-text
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
        #endregion

        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
        Assert.Equal(5, read.RichText.Runs.Count);
    }

    [Fact]
    public async Task Changing_tables()
    {
        Workbook template = Workbook.Create();
        Assert.True(template.AddSheet("Orders").IsSuccess(out Worksheet? orders));
        orders["A1"] = "Customer";
        orders["B1"] = "Amount";
        orders["C1"] = "VAT";
        orders["A2"] = "Ask AB";
        orders["B2"] = 100;
        orders["C2"] = Cell.FromFormula("Orders[[#This Row],[Amount]]*0.25");
        Assert.True(orders.AddTable(new Table("Orders"), "A1:C2").IsSuccess(out _, out _));
        orders["F1"] = "Amount";
        orders["F2"] = 1;
        Assert.True(orders.AddTable(new Table("Old"), "F1:F2").IsSuccess(out _, out _));
        await template.SaveAsync("orders-template.xlsx");

        #region example: tables-change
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
        #endregion

        Assert.Equal("A1:D4", book.Tables.Single().Range.ToString());
        Assert.Equal((CellValue)"Lind HB", sheet["A4"].Value);
    }

    [Fact]
    public async Task Named_styles_and_themes()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Budget").IsSuccess(out Worksheet? sheet));

        #region example: named-styles
        book.Theme = Theme.Office2023 with { Accent1 = "#7030A0" };      // the workbook's colours and fonts

        sheet["A1"] = Cell.Of("Budget 2026").Named(NamedStyle.Title);
        sheet["A3"] = Cell.Of("Costs").Named(NamedStyle.Heading2);
        sheet["B4"] = Cell.Of(1200).Named(NamedStyle.Good);
        sheet["B5"] = Cell.Of(-300).Named(NamedStyle.Bad);
        sheet["B6"] = Cell.Of(900).Named(NamedStyle.Total);

        NamedStyle note = new("Fine print", new Style { Italic = true, FontColor = ThemeColors.Accent1 });
        sheet["A8"] = Cell.Of("Figures in thousands").Named(note);   // in the gallery under its own name
        sheet["A9"] = Cell.Of("Purple").Background(ThemeColors.Accent1).FontColor(ThemeColors.Background1);
        #endregion

        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
        Assert.Equal(NamedStyle.Total, sheet["B6"].Style.NamedStyle);
    }

    [Fact]
    public async Task Borders_and_cell_formats()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? sheet));
        #region example: borders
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
        #endregion

        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Defined_names()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? data));
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? report));
        data["B2"] = 100;
        data["B3"] = 250;
        #region example: names
        book.DefineName("VAT", "0.25");
        book.DefineName("Sales", "Data!$B$2:$B$13");
        book.DefineName("Region", "\"North\"", report);           // local to the sheet

        report["A1"] = Cell.FromFormula("SUM(Sales)*(1+VAT)");

        foreach (DefinedNameInfo name in book.Names)
        {
            Console.WriteLine($"{name.Name} = {name.Formula} ({name.Sheet ?? "workbook"})");
        }

        book.RemoveName("Region", report);
        #endregion

        await book.RecalculateAsync();
        Assert.Equal((CellValue)437.5, report["A1"].Value);
    }

    [Fact]
    public async Task Listing_and_removing()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? sheet));
        sheet.AddConditionalFormat("B2:B20", ConditionalFormat.DataBar("#638EC6"));
        sheet.AddDataValidation("C2:C20", DataValidation.List("Yes", "No"));
        Assert.True(sheet.AddNote("D2", new Note("Check")).IsSuccess(out _, out _));
        sheet.AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/"));
        #region example: remove
        foreach (ConditionalFormatInfo rule in sheet.ConditionalFormats)
        {
            Console.WriteLine($"{rule.Type} on {rule.Ranges}");
        }

        sheet.ClearConditionalFormats("B10:B20");           // the rule keeps B2:B9
        sheet.ClearDataValidation("C2:C20");
        sheet.RemoveNote("D2");
        sheet.RemoveHyperlink("A1");
        Console.WriteLine(sheet.RemoveComment("E5").Status); // NotFound
        #endregion

        Assert.Equal("B2:B9", sheet.ConditionalFormats.Single().Ranges);
        Assert.Empty(sheet.DataValidations);
    }

    [Fact]
    public async Task Drawings_of_a_file()
    {
        Workbook template = Workbook.Create();
        Assert.True(template.AddSheet("Dashboard").IsSuccess(out Worksheet? board));
        board["A1"] = "x";
        board["B1"] = 1;
        Assert.True(board.AddShape(new Shape(ShapeKind.Rectangle) { Name = "Old logo" }, "D2:E3").IsSuccess(out _, out _));
        Assert.True(board.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("B", "Dashboard!B1:B1", "Dashboard!A1:A1")] }, "D5:H15").IsSuccess(out _, out _));
        await template.SaveAsync("dashboard.xlsx");
        #region example: drawings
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
        #endregion

        Assert.Single(sheet.Drawings);
    }

    [Fact]
    public async Task Pictures_in_cells()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Products").IsSuccess(out Worksheet? sheet));
        Assert.True(Picture.FromBytes(DrawingTests.Png).IsSuccess(out Picture? logo));
        #region example: cell-pictures
        sheet["A1"] = "Product";
        sheet["B1"] = "Picture";
        sheet["A2"] = "Chair";
        sheet["B2"] = Cell.FromPicture(logo);               // Place in Cell: sized to the cell, sorts with it
        #endregion

        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public void Find_and_replace()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Prices").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Product";
        sheet["A2"] = "Chair (old)";
        sheet["A3"] = "Table (old)";
        sheet["B2"] = Cell.FromFormula("Rates!B2*1.25");
        #region example: find-replace
        // Excel's wildcards: * any characters, ? one, ~ before either to find it as itself.
        const string Outdated = "*(old)";

        foreach (CellAddress cell in sheet.FindAll(Outdated, new FindOptions { MatchEntireCell = true }))
        {
            Console.WriteLine(cell);                         // A2, A3
        }

        sheet.Replace(" (old)", "");                         // text in the cells, and in formulas
        book.Replace("Rates!", "Prices2027!");               // every sheet; Invalid if a formula would break

        Result<CellAddress> total = sheet.Find("Total", new FindOptions { LookIn = FindIn.Values, MatchCase = true });
        #endregion

        Assert.Equal("Chair", sheet["A2"].Value.ToString());
        Assert.Equal("Prices2027!B2*1.25", sheet["B2"].Formula);
        Assert.Equal(ResultStatus.NotFound, total.Status);
    }

    [Fact]
    public async Task Checkboxes()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Tasks").IsSuccess(out Worksheet? sheet));
        #region example: checkboxes
        sheet["A1"] = "Task";
        sheet["B1"] = "Done";
        sheet["A2"] = "Order chairs";
        sheet["B2"] = Cell.Of(true).Checkbox();             // ticked; a click in Excel 365 changes it
        sheet["A3"] = "Book the room";
        sheet["B3"] = Cell.Of(false).Checkbox();
        sheet["C1"] = Cell.FromFormula("COUNTIF(B2:B3,TRUE)");
        #endregion

        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Typed_lists_in_a_workbook()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Customers").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? report));
        #region example: typed-document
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
        #endregion

        Assert.Equal(3, sheet.Read<Customer>().Count);
        Assert.Equal(2, fromTable.Count);
        using MemoryStream file = new();
        await book.SaveAsync(file);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Changing_the_charts_of_a_file()
    {
        Workbook template = Workbook.Create();
        Assert.True(template.AddSheet("Sales").IsSuccess(out Worksheet? sales));

        for (int row = 1; row <= 12; row++)
        {
            sales[row, 0] = new DateTime(2026, row, 1).ToString("MMM", CultureInfo.InvariantCulture);
            sales[row, 1] = row;
            sales[row, 2] = row * 2;
        }

        Assert.True(sales.AddChart(new Chart(ChartType.Column) { Title = "2025", Series = [new ChartSeries("2025", "B2:B13", "A2:A13")] }, "E2:L18").IsSuccess(out _, out _));
        await template.SaveAsync("sales.xlsx");
        #region example: chart-edit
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
        #endregion

        Assert.True((await Workbook.OpenAsync("sales.xlsx")).IsSuccess(out Workbook? again));
        Assert.True(again.Sheets[0].ReadChart(chart).IsSuccess(out ChartDetails? changed));
        Assert.Equal("Sales 2026", changed.Title);
        Assert.Equal([ChartType.Line], changed.Types);
    }

    [Fact]
    public async Task Tracing_formulas_and_keeping_only_values()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Budget").IsSuccess(out Worksheet? budget));
        budget["B2"] = 1200;
        budget["B3"] = 800;
        budget["B4"] = Cell.FromFormula("SUM(B2:B3)");
        budget["B6"] = Cell.FromFormula("B4*1.25");
        await book.RecalculateAsync();

        #region example: trace-values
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
        #endregion

        Assert.Equal(2, replaced);
        Assert.Null(budget["B6"].Formula);
        Assert.Equal((CellValue)2500, budget["B6"].Value);
    }

    [Fact]
    public void Filling_series_and_adding_subtotals()
    {
        Workbook book = Workbook.Create();
        book.Culture = CultureInfo.GetCultureInfo("en-US");
        Assert.True(book.AddSheet("Sales").IsSuccess(out Worksheet? sheet));

        #region example: fill-subtotal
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
        #endregion

        Assert.True(added.IsSuccess(out int rows));
        Assert.Equal(3, rows);
        Assert.Equal("Jun", sheet["A8"].Value.ToString());
        Assert.Equal("North Total", sheet["B5"].Value.ToString());
        Assert.Equal("SUBTOTAL(9,C2:C4)", sheet["C5"].Formula);
        Assert.Equal("Grand Total", sheet["B10"].Value.ToString());
    }

    [Fact]
    public async Task Goal_seek_and_iterative_calculation()
    {
        #region example: goal-seek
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
        #endregion

        Assert.Equal(0.0600699, rate, 1e-5);
        Assert.True(loan["D3"].Value.TryGetNumber(out double total));
        Assert.Equal(1020.408, total, 0.01);
    }

    [Fact]
    public async Task Changing_the_rules_and_pivot_tables_of_a_file()
    {
        Workbook template = Workbook.Create();
        Assert.True(template.AddSheet("Sales").IsSuccess(out Worksheet? source));
        source["A1"] = "Region";
        source["B1"] = "Item";
        source["C1"] = "Amount";
        string[] regions = ["North", "North", "South"];

        for (int row = 0; row < 3; row++)
        {
            source[row + 1, 0] = regions[row];
            source[row + 1, 1] = "A" + row;
            source[row + 1, 2] = (row + 1) * 10;
        }

        source.AddConditionalFormat("C2:C4", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 5, new Style { Bold = true }));
        source.AddDataValidation("D2:D4", DataValidation.List("Yes", "No"));
        Assert.True(source.AddPivotTable(new PivotTable("ByRegion", "Sales!A1:C4") { Rows = ["Region"], Values = [new PivotValue("Amount")] }, "F1").IsSuccess(out _, out _));
        await template.SaveAsync("sales.xlsx");

        #region example: rules-pivots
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
        #endregion

        Assert.True((await Workbook.OpenAsync("sales.xlsx")).IsSuccess(out Workbook? again));
        Assert.Equal("C2:C100", again.Sheets[0].ConditionalFormats[0].Ranges);
        Assert.Equal("\"Yes,No,Maybe\"", again.Sheets[0].DataValidations[0].Formula1);
        Assert.True(again.ReadPivotTable("ByRegion").IsSuccess(out PivotTable? saved));
        Assert.Equal(["Item"], saved.Rows);
    }

    [Fact]
    public async Task Combination_charts_pictures_in_cells_and_html()
    {
        Workbook template = Workbook.Create();
        Assert.True(template.AddSheet("Sales").IsSuccess(out Worksheet? sales));

        for (int row = 1; row <= 4; row++)
        {
            sales[row, 0] = "Q" + row;
            sales[row, 1] = row * 10;
            sales[row, 2] = row * 3;
        }

        Assert.True(sales.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("Sales", "B2:B5", "A2:A5"), new ChartSeries("Margin", "C2:C5", "A2:A5")] }, "E2:L18").IsSuccess(out _, out _));
        await template.SaveAsync("sales.xlsx");
        Assert.True(Picture.FromBytes(DrawingTests.Png).IsSuccess(out Picture? logo));

        #region example: combo-html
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
        #endregion

        Assert.StartsWith("<table", table);
        Assert.True((await Workbook.OpenAsync("sales.xlsx")).IsSuccess(out Workbook? again));
        Assert.True(again.Sheets[0].ReadChart(chart).IsSuccess(out ChartDetails? details));
        Assert.Equal([ChartType.Column, ChartType.Line], details.Types);
        Assert.NotNull(again.Sheets[0]["A7"].Picture);
    }

    [Fact]
    public async Task Changing_sparklines_and_splitting_the_window()
    {
        Workbook template = Workbook.Create();
        Assert.True(template.AddSheet("Sales").IsSuccess(out Worksheet? sales));

        for (int row = 1; row <= 3; row++)
        {
            for (int month = 1; month <= 12; month++)
            {
                sales[row, month] = (row * month) % 7;
            }
        }

        Assert.True(sales.AddSparklines(new Sparklines(SparklineType.Line, "B2:M4"), "N2:N4").IsSuccess(out _, out _));
        Assert.True(sales.AddSparklines(new Sparklines(SparklineType.Column, "B2:M4"), "O2:O4").IsSuccess(out _, out _));
        await template.SaveAsync("sales.xlsx");

        #region example: sparklines-panes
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
        #endregion

        Assert.True((await Workbook.OpenAsync("sales.xlsx")).IsSuccess(out Workbook? again));
        SparklineGroupInfo saved = Assert.Single(again.Sheets[0].SparklineGroups);
        Assert.Equal("#00B050", saved.Sparklines.Color);
        Assert.Equal("Sales!B2:G4", saved.Sparklines.Data);
        Assert.Equal(2, again.Sheets[0].SplitRows);
        Assert.Equal(1, again.Sheets[0].SplitColumns);
    }

    [Fact]
    public async Task Document_properties()
    {
        Workbook template = Workbook.Create();
        template.AddSheet("Budget");
        template.Properties.Author = "Finance";
        template.Properties.SetCustom("Department", "Sales");
        await template.SaveAsync("budget.xlsx");

        #region example: document-properties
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
        #endregion

        Assert.True((await Workbook.OpenAsync("budget.xlsx")).IsSuccess(out Workbook? again));
        Assert.Equal("Budget 2027", again.Properties.Title);
        Assert.Equal("Finance", again.Properties.Author);
        Assert.Equal(["Version", "Approved", "Due"], again.Properties.Custom.Select(custom => custom.Name));
    }

    [Fact]
    public async Task Renaming_and_removing_sheets()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: sheets-rename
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
        #endregion

        Assert.True(renamed.IsSuccess(out _, out _));
        Assert.True(removed.IsSuccess(out _, out _));
        Assert.Equal("'Budget 2027'!B2*2", notes!["A1"].Formula);
        Assert.Equal(["Budget 2027"], book.Sheets.Select(each => each.Name));
    }

    [Fact]
    public async Task Charts()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: charts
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
        #endregion

        Assert.True(added.IsSuccess(out _, out _));
        Assert.True(other.IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.NotFound, status);
        Assert.Empty(TestFiles.Validate(new MemoryStream(await File.ReadAllBytesAsync("budget-charts.xlsx"))));
    }

    [Fact]
    public async Task Pictures()
    {
        await File.WriteAllBytesAsync("logo.png", DrawingTests.Png);

        #region example: pictures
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
        #endregion

        Assert.Empty(TestFiles.Validate(new MemoryStream(await File.ReadAllBytesAsync("pictures.xlsx"))));
    }

    [Fact]
    public async Task Dashboard()
    {
        #region example: dashboard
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
        #endregion

        Assert.Empty(TestFiles.Validate(new MemoryStream(await File.ReadAllBytesAsync("dashboard.xlsx"))));
    }

    [Fact]
    public async Task Charts_styled()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: charts-styled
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
        #endregion

        Assert.True(added.IsSuccess(out _, out _));
        Assert.Empty(TestFiles.Validate(new MemoryStream(await File.ReadAllBytesAsync("budget-styled.xlsx"))));
    }

    [Fact]
    public async Task Sheet_view()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: sheet-view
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
        #endregion

        Assert.True(linked.IsSuccess(out _, out _));
        Assert.True((await Workbook.OpenAsync("budget-view.xlsx")).IsSuccess(out Workbook? saved));
        Assert.Equal(120, saved!.Sheets[0].View.Zoom);
        Assert.Empty(TestFiles.Validate(new MemoryStream(await File.ReadAllBytesAsync("budget-view.xlsx"))));
    }

    [Fact]
    public async Task Conditional_formatting()
    {
        await CreateBudgetAsync("budget.xlsx");

        #region example: conditional-formatting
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
        #endregion

        Assert.Empty(TestFiles.Validate(new MemoryStream(await File.ReadAllBytesAsync("budget-rules.xlsx"))));
        Assert.Throws<ArgumentException>(() => ConditionalFormat.WhenCell(ComparisonOperator.Equal, 1, new Style { FontSize = 20 }));
    }

    [Fact]
    public async Task Macros()
    {
        await CreateBudgetAsync("upload.xlsm");

        #region example: macros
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
        #endregion

        Assert.True(File.Exists("clean.xlsx"));
    }

    [Fact]
    public async Task ActiveContentAndLinks()
    {
        await using (MemoryStream upload = new ActiveWorkbook().AddMacroSheet().AddExternalWorkbookLink().AddDdeLink().Build())
        {
            await File.WriteAllBytesAsync("upload.xlsx", upload.ToArray());
        }

        #region example: active-content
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
        #endregion

        Assert.Equal(ActiveContent.None, book.ActiveContent);
        Assert.True((await Workbook.OpenAsync("clean.xlsx")).IsSuccess(out Workbook? clean));
        Assert.Equal(ActiveContent.None, clean.ActiveContent);
        Assert.Equal((CellValue)84, clean.Sheets[0]["B1"].Value);
    }

    [Fact]
    public async Task Pivot_tables_and_slicers()
    {
        await CreateSalesAsync("sales.xlsx");

        #region example: pivot-tables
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
        #endregion

        Assert.True(added.IsSuccess(out _, out _), added.Error);
        Assert.Equal((CellValue)3275, dashboard["B6"].Value);
        Assert.Equal((CellValue)"Grand Total", pivots["A16"].Value);
        Assert.Equal((CellValue)"Product", pivots["F3"].Value);
        await using FileStream file = File.OpenRead("dashboard.xlsx");
        MemoryStream copy = new();
        await file.CopyToAsync(copy);
        Assert.Empty(TestFiles.Validate(copy));
    }

    [Fact]
    public async Task Pivot_tables_of_a_template()
    {
        await CreateSalesAsync("sales.xlsx");
        Assert.True((await Workbook.OpenAsync("sales.xlsx")).IsSuccess(out Workbook? source));
        Assert.True(source.AddSheet("Pivots").IsSuccess(out Worksheet? sheet));
        Assert.True(sheet.AddPivotTable(new PivotTable("SalesByMonth", "Data!A1:F49") { Rows = ["Month"], Values = [new PivotValue("Sales")] }, "A3").IsSuccess(out _, out _));
        Assert.True((await source.SaveAsync("template.xlsx")).IsSuccess(out _, out _));

        #region example: pivot-template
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
        #endregion

        Assert.Equal("A3:B16", Assert.Single(book.PivotTables).Location.ToString());
        Assert.Equal(48, Assert.Single(book.PivotCaches).RecordCount);
        await using FileStream file = File.OpenRead("dashboard-2027.xlsx");
        MemoryStream copy = new();
        await file.CopyToAsync(copy);
        Assert.Contains("refreshOnLoad=\"1\"", TestFiles.ReadPart(copy, "xl/pivotCache/pivotCacheDefinition1.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void Every_README_example_is_code_that_runs_here()
    {
        string source = File.ReadAllText(SourcePath());
        string readme = File.ReadAllText(Path.Combine(Path.GetDirectoryName(SourcePath())!, "..", "..", "README.md"));
        Dictionary<string, string> regions = [];

        foreach (Match match in Regex.Matches(source, @"^[ \t]*#region example: (?<name>[\w-]+)\r?\n(?<code>.*?)^[ \t]*#endregion", RegexOptions.Multiline | RegexOptions.Singleline))
        {
            regions[match.Groups["name"].Value] = Dedent(match.Groups["code"].Value);
        }

        Dictionary<string, string> blocks = [];

        foreach (Match match in Regex.Matches(readme, @"<!-- example: (?<name>[\w-]+) -->\r?\n```csharp\r?\n(?<code>.*?)```", RegexOptions.Singleline))
        {
            blocks[match.Groups["name"].Value] = Normalize(match.Groups["code"].Value);
        }

        Assert.Equal(regions.Keys.Order(StringComparer.Ordinal), blocks.Keys.Order(StringComparer.Ordinal));

        foreach ((string name, string code) in regions)
        {
            Assert.True(code == blocks[name], $"The README example '{name}' is not the code in ReadmeExamples.cs.\n--- README ---\n{blocks[name]}\n--- test ---\n{code}");
        }

        // Every csharp block in the README is a tested example.
        Assert.Equal(blocks.Count, Regex.Count(readme, "```csharp"));
    }

    private static async Task WriteToResponseAsync(Stream response)
    {
        #region example: stream-write-to-stream
        // Any writable stream, also one that cannot seek, such as an HTTP response body.
        // leaveOpen: true, so that the response is not closed with the writer.
        await using XlsxWriter writer = await XlsxWriter.CreateAsync(response, leaveOpen: true);

        if ((await writer.AddSheetAsync("Export")).IsSuccess(out SheetWriter? sheet) == true)
        {
            await sheet.WriteRowAsync(["Exported", DateTime.UtcNow]);
        }

        await writer.CompleteAsync();   // or let `await using` complete it
        #endregion
    }

    private static async Task ToStreamAsync(Stream input, Stream output)
    {
        #region example: document-streams
        // A workbook from a stream (an upload, a blob) and back to one (a response, a blob).
        Result<Workbook> opened = await Workbook.OpenAsync(input, KalkylLimits.Default);

        if (opened.IsSuccess(out Workbook? book) == true)
        {
            book.Sheets[0]["A1"] = "Checked";
            await book.SaveAsync(output);   // the stream is left open
        }
        #endregion
    }

    private static async Task<string> HandleUploadAsync(Stream upload)
    {
        #region example: upload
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
        #endregion
    }

    private static IEnumerable<Customer> LoadCustomers()
    {
        yield return new Customer { Name = "Ada", Balance = 1m };

        yield return new Customer { Name = "Alan", Balance = 2m };
    }

    private static async IAsyncEnumerable<Customer> LoadCustomersAsync()
    {
        foreach (Customer customer in LoadCustomers())
        {
            await Task.Yield();

            yield return customer;
        }
    }

    private static async Task WriteSampleAsync(string path)
    {
        Result<XlsxWriter> created = await XlsxWriter.CreateAsync(path);
        Assert.True(created.IsSuccess(out XlsxWriter? writer));

        await using (writer)
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "Sales");
            await sheet.WriteRowAsync(["Product", "Units", "Sold on", "Paid"]);
            await sheet.WriteRowAsync(["Tea", 3, new DateTime(2026, 1, 2), true]);
            await sheet.WriteRowAsync([]);
        }
    }

    private static async Task CreateBudgetAsync(string path)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Budget").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Month";
        sheet["B1"] = "Amount";
        sheet["C1"] = "Target";
        sheet["D1"] = "Note";

        for (int month = 1; month <= 12; month++)
        {
            sheet[month, 0] = new DateOnly(2026, month, 1);
            sheet[month, 1] = month * 1000;
            sheet[month, 2] = 6000;
            sheet[month, 3] = "on time";
        }

        sheet.SetFormula(13, 1, "SUM(B2:B13)");
        sheet.SetColumnWidth(0, 14);
        sheet.FreezePanes(1);
        await book.RecalculateAsync();
        Assert.True((await book.SaveAsync(path)).IsSuccess(out _, out _));
    }

    /// <summary>Data!A1:F49: Year, Month, Region, Product, Sales and Units for 2025 and 2026, two regions a month.</summary>
    private static async Task CreateSalesAsync(string path)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        string[] months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
        string[] headings = ["Year", "Month", "Region", "Product", "Sales", "Units"];
        string[] products = ["A", "B"];

        for (int column = 0; column < headings.Length; column++)
        {
            sheet[0, column] = headings[column];
        }

        int row = 1;

        foreach (int year in new[] { 2025, 2026 })
        {
            for (int month = 0; month < months.Length; month++)
            {
                foreach (string region in new[] { "North", "South" })
                {
                    sheet[row, 0] = year;
                    sheet[row, 1] = months[month];
                    sheet[row, 2] = region;
                    sheet[row, 3] = products[row % 2];
                    sheet[row, 4] = 1000 + (month * 100) + (row * 25);
                    sheet[row, 5] = 10 + (row % 7);
                    row++;
                }
            }
        }

        Assert.True((await book.SaveAsync(path)).IsSuccess(out _, out _));
    }

    private static async Task<int> CountRowsAsync(string path, string sheetName)
    {
        await using FileStream file = File.OpenRead(path);
        await using XlsxReader reader = await TestFiles.OpenAsync(file);
        Assert.True(reader.Sheet(sheetName).IsSuccess(out SheetReader? sheet));
        int count = 0;

        await foreach (Row row in sheet.ReadRowsAsync())
        {
            count++;
        }

        return count;
    }

    private static string SourcePath([CallerFilePath] string path = "")
    {
        return path;
    }

    private static string Dedent(string code)
    {
        string[] lines = Normalize(code).Split('\n');
        int indent = lines.Where(line => line.Trim().Length > 0).Select(line => line.Length - line.TrimStart().Length).DefaultIfEmpty(0).Min();
        List<string> dedented = [];

        foreach (string line in lines)
        {
            if (line.Length >= indent)
            {
                dedented.Add(line[indent..]);
            }
            else
            {
                dedented.Add(line.TrimStart());
            }
        }

        return Normalize(string.Join('\n', dedented));
    }

    private static string Normalize(string code)
    {
        return code.Replace("\r\n", "\n", StringComparison.Ordinal).TrimEnd() + "\n";
    }
}

/// <summary>The README examples change the current directory, so they run alone.</summary>
[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class ReadmeGroup
{
    public const string Name = "README examples";
}
