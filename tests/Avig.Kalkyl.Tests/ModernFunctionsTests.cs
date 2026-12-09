namespace Avig.Kalkyl.Tests;

/// <summary>
/// TRIMRANGE, trim references, PERCENTOF and IMAGE. The answer key is Excel 365 via COM on the same
/// cells (B3:B5 = 10, 20, 30... as 30, 40, 50 and C4 = 7), with the formulas as Excel saved them:
/// TRIMRANGE with _xlfn., and B:.B as _xlfn._TRO_TRAILING(B:B), B1.:B20 as _TRO_LEADING and
/// B1.:.B20 as _TRO_ALL.
/// </summary>
public class ModernFunctionsTests
{
    private static Worksheet NewSheet()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["B3"] = 30;
        sheet["B4"] = 40;
        sheet["B5"] = 50;
        sheet["C4"] = 7;

        return sheet;
    }

    private static CellValue Evaluate(Worksheet sheet, string formula)
    {
        Assert.True(sheet.Workbook.Evaluate(formula, sheet).IsSuccess(out CellValue value));

        return value;
    }

    [Theory]
    [InlineData("ROWS(TRIMRANGE(A1:E10))", 3)]
    [InlineData("COLUMNS(TRIMRANGE(A1:E10))", 2)]
    [InlineData("ROWS(TRIMRANGE(A1:E10,2))", 5)]
    [InlineData("ROWS(TRIMRANGE(A1:E10,1))", 8)]
    [InlineData("ROWS(TRIMRANGE(A1:E10,0,3))*100+COLUMNS(TRIMRANGE(A1:E10,0,3))", 1002)]
    [InlineData("SUM(B:.B)", 120)]
    [InlineData("ROWS(B1:.B20)", 5)]
    [InlineData("ROWS(B1.:B20)", 18)]
    [InlineData("ROWS(B1.:.B20)", 3)]
    [InlineData("ROWS(_xlfn._TRO_ALL(B1:B20))", 3)]
    [InlineData("PERCENTOF(B3:B4,B3:B5)", 0.583333333333333)]
    [InlineData("PERCENTOF(10,40)", 0.25)]
    public void Results_are_Excels(string formula, double expected)
    {
        Assert.True(Evaluate(NewSheet(), formula).TryGetNumber(out double number));
        Assert.Equal(expected, number, 1e-12);
    }

    [Theory]
    [InlineData("TRIMRANGE(F1:F5)", "#REF!")]
    [InlineData("PERCENTOF(B3:B5,0)", "#DIV/0!")]
    [InlineData("PERCENTOF(B3:B4,\"a\")", "#VALUE!")]
    [InlineData("ROWS(TRIMRANGE(A1:E10,4))", "#VALUE!")]
    [InlineData("IMAGE(1)", "#VALUE!")]
    [InlineData("IMAGE(\"https://example.com/a.png\",\"alt\",5)", "#VALUE!")]
    [InlineData("IMAGE(\"https://example.com/a.png\")", "#VALUE!")]
    public void Errors_are_Excels(string formula, string expected)
    {
        Assert.Equal(CellValue.Error(expected), Evaluate(NewSheet(), formula));
    }

    [Fact]
    public async Task A_trimmed_range_spills_and_follows_new_rows()
    {
        Worksheet sheet = NewSheet();
        sheet["H20"] = Cell.FromFormula("TRIMRANGE(B1:C6,3,3)");
        sheet["J1"] = Cell.FromFormula("SUM(B:.B)");
        await sheet.Workbook.RecalculateAsync();
        Assert.Equal((CellValue)30, sheet["H20"].Value);
        Assert.Equal((CellValue)7, sheet["I21"].Value);
        Assert.Equal((CellValue)50, sheet["H22"].Value);

        // A cell set below the data is in the trimmed range from now on.
        sheet["B9"] = 5;
        await sheet.Workbook.RecalculateAsync();
        Assert.Equal((CellValue)125, sheet["J1"].Value);

        Assert.True(sheet.InsertRows(0).IsSuccess(out _, out _));
        Assert.Equal("SUM(B:.B)", sheet["J2"].Formula);
        Assert.Equal("TRIMRANGE(B2:C7,3,3)", sheet["H21"].Formula);
    }

    [Fact]
    public async Task Trim_references_are_saved_as_Excel_saves_them_and_read_back()
    {
        Worksheet sheet = NewSheet();
        sheet["H6"] = Cell.FromFormula("SUM(B:.B)");
        sheet["H7"] = Cell.FromFormula("ROWS(B1.:B20)");
        sheet["H8"] = Cell.FromFormula("ROWS(S!B1.:.B20)");
        sheet["H9"] = Cell.FromFormula("ROWS(TRIMRANGE(A1:E10))");
        await sheet.Workbook.RecalculateAsync();

        using MemoryStream stream = new();
        await sheet.Workbook.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        string xml = TestFiles.ReadPart(stream, "xl/worksheets/sheet1.xml");
        Assert.Contains("<f>SUM(_xlfn._TRO_TRAILING(B:B))</f>", xml);
        Assert.Contains("<f>ROWS(_xlfn._TRO_LEADING(B1:B20))</f>", xml);
        Assert.Contains("<f>ROWS(_xlfn._TRO_ALL(S!B1:B20))</f>", xml);
        Assert.Contains("<f>ROWS(_xlfn.TRIMRANGE(A1:E10))</f>", xml);

        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? again));
        await again.RecalculateAsync(RecalculationScope.All);
        Assert.Equal((CellValue)120, again.Sheets[0]["H6"].Value);
        Assert.Equal((CellValue)18, again.Sheets[0]["H7"].Value);
        Assert.Equal((CellValue)3, again.Sheets[0]["H8"].Value);
    }
}
