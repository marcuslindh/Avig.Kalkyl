using System.Globalization;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Data, Subtotal. The answer key is Excel 365 (Swedish) via COM: Range.Subtotal on the same list gave
/// these rows, labels, SUBTOTAL formulas and outline levels (COM's OutlineLevel is the file's level + 1),
/// the labels bold, and with the summary above, outlinePr summaryBelow="0".
/// </summary>
public class SubtotalTests
{
    private static Worksheet List(string culture = "sv-SE")
    {
        Workbook book = Workbook.Create();
        book.Culture = CultureInfo.GetCultureInfo(culture);
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        object[][] data = [["Region", "Item", "Sales", "Units"], ["North", "A", 10, 1], ["North", "B", 20, 2], ["South", "A", 30, 3], ["South", "C", 40, 4], ["South", "D", 50, 5], ["West", "A", 60, 6]];

        for (int row = 0; row < data.Length; row++)
        {
            for (int column = 0; column < 4; column++)
            {
                sheet[row, column] = data[row][column] switch
                {
                    string text => Cell.Of(text),
                    int number => Cell.Of(number),
                    _ => Cell.Empty,
                };
            }
        }

        sheet["F1"] = Cell.FromFormula("C7");

        return sheet;
    }

    /// <summary>A row as Excel's dump: level, bold label, the four cells.</summary>
    private static string Row(Worksheet sheet, int row)
    {
        string cells = string.Join(" | ", Enumerable.Range(0, 4).Select(column => sheet[row, column] switch
        {
            { Formula: string formula } => "=" + formula,
            Cell cell => cell.Value.ToString(),
        }));

        return "L" + (sheet.GetRowOutlineLevel(row) + 1) + " b" + Convert.ToInt32(sheet[row, 0].Style.Bold) + ": " + cells;
    }

    [Fact]
    public async Task Totals_below_each_group_as_Excel_inserts_them()
    {
        Worksheet sheet = List();

        Assert.True(sheet.Subtotal("A1:D7", 0, SubtotalFunction.Sum, [2, 3]).IsSuccess(out int added));

        Assert.Equal(4, added);
        string[] expected =
        [
            "L1 b0: Region | Item | Sales | Units",
            "L3 b0: North | A | 10 | 1",
            "L3 b0: North | B | 20 | 2",
            "L2 b1: North Summa |  | =SUBTOTAL(9,C2:C3) | =SUBTOTAL(9,D2:D3)",
            "L3 b0: South | A | 30 | 3",
            "L3 b0: South | C | 40 | 4",
            "L3 b0: South | D | 50 | 5",
            "L2 b1: South Summa |  | =SUBTOTAL(9,C5:C7) | =SUBTOTAL(9,D5:D7)",
            "L3 b0: West | A | 60 | 6",
            "L2 b1: West Summa |  | =SUBTOTAL(9,C9:C9) | =SUBTOTAL(9,D9:D9)",
            "L1 b1: Totalsumma |  | =SUBTOTAL(9,C2:C9) | =SUBTOTAL(9,D2:D9)",
        ];
        Assert.Equal(expected, Enumerable.Range(0, 11).Select(row => Row(sheet, row)));
        Assert.True(sheet.SummaryRowsBelow);

        // A formula that pointed into the list follows its cell, as rows were inserted.
        Assert.Equal("C9", sheet["F1"].Formula);
        await sheet.Workbook.RecalculateAsync(RecalculationScope.All);
        Assert.Equal((CellValue)210, sheet["C11"].Value);
        Assert.Equal((CellValue)120, sheet["C8"].Value);

        using MemoryStream stream = new();
        await sheet.Workbook.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        Assert.Contains("outlineLevelRow=\"2\"", TestFiles.ReadPart(stream, "xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public async Task Totals_above_set_the_summary_rows_above()
    {
        Worksheet sheet = List();

        Assert.True(sheet.Subtotal("A1:D7", 0, SubtotalFunction.Average, [2], summaryBelow: false).IsSuccess(out _));

        string[] expected =
        [
            "L1 b0: Region | Item | Sales | Units",
            "L1 b1: Totalt medelvärde |  | =SUBTOTAL(1,C4:C11) | ",
            "L2 b1: North Medel |  | =SUBTOTAL(1,C4:C5) | ",
            "L3 b0: North | A | 10 | 1",
            "L3 b0: North | B | 20 | 2",
            "L2 b1: South Medel |  | =SUBTOTAL(1,C7:C9) | ",
            "L3 b0: South | A | 30 | 3",
            "L3 b0: South | C | 40 | 4",
            "L3 b0: South | D | 50 | 5",
            "L2 b1: West Medel |  | =SUBTOTAL(1,C11:C11) | ",
            "L3 b0: West | A | 60 | 6",
        ];
        Assert.Equal(expected, Enumerable.Range(0, 11).Select(row => Row(sheet, row)));
        Assert.False(sheet.SummaryRowsBelow);

        using MemoryStream stream = new();
        await sheet.Workbook.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        Assert.Contains("<outlinePr summaryBelow=\"0\" />", TestFiles.ReadPart(stream, "xl/worksheets/sheet1.xml"));
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? again));
        Assert.False(again.Sheets[0].SummaryRowsBelow);
    }

    [Fact]
    public void English_labels_and_removing_them_again()
    {
        Worksheet sheet = List("en-US");
        Assert.True(sheet.Subtotal("A1:D7", 0, SubtotalFunction.Count, [3]).IsSuccess(out _));
        Assert.Equal("North Count", sheet["A4"].Value.ToString());
        Assert.Equal("Grand Count", sheet["A11"].Value.ToString());
        Assert.Equal("SUBTOTAL(3,D2:D9)", sheet["D11"].Formula);

        Assert.True(sheet.RemoveSubtotals("A1:D11").IsSuccess(out int removed));

        Assert.Equal(4, removed);
        Assert.Equal("West", sheet["A7"].Value.ToString());
        Assert.True(sheet["A8"].Value.IsEmpty);
        Assert.All(Enumerable.Range(0, 8), row => Assert.Equal(0, sheet.GetRowOutlineLevel(row)));
        Assert.Equal("C7", sheet["F1"].Formula);
    }

    [Fact]
    public void A_wrong_list_or_column_is_refused()
    {
        Worksheet sheet = List();

        Assert.Equal(ResultStatus.Invalid, sheet.Subtotal("A1:D1", 0, SubtotalFunction.Sum, [2]).Status);
        Assert.Equal(ResultStatus.Invalid, sheet.Subtotal("A1:D7", 5, SubtotalFunction.Sum, [2]).Status);
        Assert.Equal(ResultStatus.Invalid, sheet.Subtotal("A1:D7", 0, SubtotalFunction.Sum, []).Status);
        Assert.Equal(ResultStatus.Invalid, sheet.Subtotal("A1:D7", 0, SubtotalFunction.Sum, [6]).Status);
    }
}
