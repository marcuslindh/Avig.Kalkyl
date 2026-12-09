namespace Avig.Kalkyl.Tests;

/// <summary>Typed lists in the document model: written into a worksheet, read from it and from Excel tables, and appended.</summary>
public class DocumentMappingTests
{
    private static readonly Point[] Points = [new() { X = 1, Y = 2 }, new() { X = 3, Y = 4 }];

    private static async Task<Workbook> ReopenAsync(Workbook book)
    {
        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? opened));

        return opened;
    }

    private static List<T> Values<T>(IReadOnlyList<Result<T>> results)
    {
        List<T> values = [];

        foreach (Result<T> result in results)
        {
            Assert.True(result.IsSuccess(out T? value));
            values.Add(value);
        }

        return values;
    }

    [Fact]
    public async Task Items_are_written_into_a_sheet_and_read_back()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Points";

        CellRange range = sheet.Write(Points, new CellAddress(2, 1));

        Assert.Equal("B3:C5", range.ToString());
        Assert.Equal("X", sheet["B3"].Value.ToString());
        Assert.True(sheet["B3"].Style.Bold);
        Assert.Equal((CellValue)4, sheet["C5"].Value);

        // The title above is not a header with the columns, so reading starts from a header of its own.
        sheet["A1"] = Cell.Empty;
        Workbook again = await ReopenAsync(book);
        Assert.Equal(Points, Values(again.Sheets[0].Read<Point>()));
    }

    [Fact]
    public void Column_formats_and_widths_come_with_the_items()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        sheet.Write([new Customer { Name = "Ada", Balance = 12.5m, Since = new DateOnly(2026, 1, 2) }]);

        int name = Array.IndexOf([.. Customer.KalkylMap.Columns.Select(column => column.Header)], "Namn");
        int balance = Array.IndexOf([.. Customer.KalkylMap.Columns.Select(column => column.Header)], "Balance");
        Assert.Equal(30, sheet.GetColumnWidth(name));
        Assert.Equal("# ##0.00", sheet[1, balance].Style.NumberFormat);
        Customer read = Values(sheet.Read<Customer>()).Single();
        Assert.Equal("Ada", read.Name);
        Assert.Equal(12.5m, read.Balance);
        Assert.Equal(new DateOnly(2026, 1, 2), read.Since);
    }

    [Fact]
    public async Task A_table_is_written_and_read_by_name()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(sheet.WriteTable(Points, new Table("Points"), new CellAddress(4, 2)).IsSuccess(out _, out _));
        Assert.True(sheet.WriteTable(Array.Empty<Point>(), new Table("Nothing"), new CellAddress(4, 6)).IsSuccess(out _, out _));
        sheet["A1"] = "Something else above";

        Assert.Equal("C5:D7", Assert.Single(book.Tables, table => table.Name == "Points").Range.ToString());
        Assert.Equal("G5:H6", Assert.Single(book.Tables, table => table.Name == "Nothing").Range.ToString());
        Workbook again = await ReopenAsync(book);
        Assert.Equal(Points, Values(again.ReadTable<Point>("points")));
        Assert.Empty(again.ReadTable<Point>("Nothing"));
        Assert.Equal(ResultStatus.NotFound, Assert.Single(again.ReadTable<Point>("Missing")).Status);
    }

    [Fact]
    public void A_table_with_its_columns_in_another_order_and_a_totals_row_is_read()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["B2"] = "Y";
        sheet["C2"] = "Other";
        sheet["D2"] = "X";
        sheet["B3"] = 2;
        sheet["D3"] = 1;
        sheet["B4"] = 4;
        sheet["D4"] = 3;
        Table table = new("Shuffled");
        table.Totals["Y"] = TotalsFunction.Sum;
        Assert.True(sheet.AddTable(table, "B2:D5").IsSuccess(out _, out _));

        Assert.Equal(Points, Values(book.ReadTable<Point>("Shuffled")));
    }

    [Fact]
    public void Items_are_appended_under_the_header_the_sheet_has()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Y";
        sheet["B1"] = "Note";
        sheet["C1"] = "X";
        sheet["A2"] = 0;
        sheet["C2"] = 0;

        Assert.True(sheet.Append(Points).IsSuccess(out int added));

        Assert.Equal(2, added);
        Assert.Equal((CellValue)2, sheet["A3"].Value);
        Assert.Equal((CellValue)1, sheet["C3"].Value);
        Assert.Equal((CellValue)3, sheet["C4"].Value);
        Assert.True(sheet["B3"].Value.IsEmpty);
        Assert.Equal(3, sheet.Read<Point>().Count);

        Assert.True(book.AddSheet("Empty").IsSuccess(out Worksheet? empty));
        Assert.Equal(ResultStatus.Invalid, empty.Append(Points).Status);
        empty["A1"] = "Something";
        Assert.Equal(ResultStatus.Invalid, empty.Append([new Customer { Name = "Ada" }]).Status);
    }
}
