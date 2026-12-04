using System.Globalization;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// VSTACK and HSTACK over a 3D reference, INDIRECT in R1C1 style, and CHOOSE with an array as
/// its index over references. Each formula is in Main!Z10, as in the COM script: R[-9]C[-25]
/// counts from there. Every expected value is what Excel 365 (via COM) gave for the same formula on
/// the same sheets, 2026-12-03, its items in row order, a blank cell as 0. INDIRECT("R",FALSE) in Z10
/// is left out: it is the formula's own row, a circular reference, which Excel shows as 0.
/// </summary>
public class StackIndirectChooseTests
{
    private static Workbook Book(out Worksheet main)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Main").IsSuccess(out Worksheet? first));
        main = first;
        main["A1"] = 3;
        main["A2"] = 4;
        main["A3"] = 5;
        main["B1"] = 6;
        main["B2"] = 19;
        main["B3"] = 3;
        main["C1"] = "x";
        main["C2"] = "y";
        main["C3"] = "z";
        int month = 1;

        foreach (string name in new[] { "Jan", "Feb", "Mar" })
        {
            Assert.True(book.AddSheet(name).IsSuccess(out Worksheet? sheet));
            sheet["A1"] = month;
            sheet["B1"] = month * 10;
            sheet["A2"] = month * 100;

            if (name != "Feb")
            {
                sheet["B2"] = "t" + month.ToString(CultureInfo.InvariantCulture);
            }

            month++;
        }

        return book;
    }

    [Theory]
    [InlineData("=VSTACK(Jan:Mar!A1:B2)", "1, 10, 100, t1, 2, 20, 200, 0, 3, 30, 300, t3")]
    [InlineData("=HSTACK(Jan:Mar!A1:B2)", "1, 10, 2, 20, 3, 30, 100, t1, 200, 0, 300, t3")]
    [InlineData("=VSTACK(Jan:Mar!A1)", "1, 2, 3")]
    [InlineData("=HSTACK(Jan:Mar!B2)", "t1, 0, t3")]
    [InlineData("=VSTACK(Jan:Mar!A1:A2,A1:A3)", "1, 100, 2, 200, 3, 300, 3, 4, 5")]
    [InlineData("=SUM(VSTACK(Jan:Mar!A1:B2))", "666")]
    [InlineData("=ROWS(VSTACK(Feb:Jan!A1:B1))", "2")]
    [InlineData("=VSTACK(Mar:Jan!A1)", "1, 2, 3")]
    [InlineData("=INDIRECT(\"R1C1\",FALSE)", "3")]
    [InlineData("=INDIRECT(\"R2C2\",FALSE)", "19")]
    [InlineData("=INDIRECT(\"R1K1\",FALSE)", "#REF!")]
    [InlineData("=SUM(INDIRECT(\"R1C1:R3C2\",FALSE))", "40")]
    [InlineData("=SUM(INDIRECT(\"C1\",FALSE))", "12")]
    [InlineData("=SUM(INDIRECT(\"R2\",FALSE))", "23")]
    [InlineData("=SUM(INDIRECT(\"Jan!R1C1:R2C1\",FALSE))", "101")]
    [InlineData("=INDIRECT(\"R[-9]C[-25]\",FALSE)", "3")]
    [InlineData("=INDIRECT(\"RC[-24]\",FALSE)", "0")]
    [InlineData("=INDIRECT(\"R[-20]C\",FALSE)", "0")]
    [InlineData("=INDIRECT(\"r1c1\",FALSE)", "3")]
    [InlineData("=INDIRECT(\"R0C1\",FALSE)", "#REF!")]
    [InlineData("=INDIRECT(\"A1\",FALSE)", "#REF!")]
    [InlineData("=SUM(INDIRECT(\"C[-25]:C[-24]\",FALSE))", "40")]
    [InlineData("=CHOOSE({1,2},A1:A3,B1:B3)", "3, 6, 4, 19, 5, 3")]
    [InlineData("=SUM(CHOOSE({1,2},A1:A3,B1:B3))", "40")]
    [InlineData("=CHOOSE({1;2},A1,B1)", "3, 6")]
    [InlineData("=CHOOSE({2,1},A1:A3,C1:C3)", "x, 3, y, 4, z, 5")]
    [InlineData("=VLOOKUP(19,CHOOSE({1,2},B1:B3,A1:A3),2,FALSE)", "4")]
    [InlineData("=CHOOSE({1,3},A1:A2,B1:B2,C1:C2)", "3, x, 4, y")]
    [InlineData("=CHOOSE({1,2;2,1},A1:A2,B1:B2)", "3, 6, 19, 4")]
    [InlineData("=INDIRECT(\"R[-10]C\",FALSE)", "0")]
    [InlineData("=ROW(INDIRECT(\"R[-20]C\",FALSE))", "1048566")]
    [InlineData("=COLUMN(INDIRECT(\"RC[30]\",FALSE))", "56")]
    [InlineData("=ROW(INDIRECT(\"R[1048570]C\",FALSE))", "4")]
    [InlineData("=INDIRECT(\"R1C1:R2C2\",FALSE)", "3, 6, 4, 19")]
    [InlineData("=INDIRECT(\"R1048577C1\",FALSE)", "#REF!")]
    [InlineData("=INDIRECT(\"RC\",FALSE)", "0")]
    [InlineData("=INDIRECT(\"R1C1:C2\",FALSE)", "3, 6")]
    [InlineData("=INDIRECT(\"R[ -1]C\",FALSE)", "#REF!")]
    [InlineData("=INDIRECT(\"R[+1]C[-1]\",FALSE)", "0")]
    [InlineData("=INDIRECT(\" R1C1\",FALSE)", "#REF!")]
    public async Task Results_match_Excel(string formula, string expected)
    {
        Workbook book = Book(out Worksheet main);
        main["Z10"] = Cell.FromFormula(formula);

        await book.RecalculateAsync(RecalculationScope.All);

        List<string> items = [];
        (int lastRow, int lastColumn) = (9, 25);

        if (main.Spills.TryGetValue((9, 25), out (int LastRow, int LastColumn) spill) == true)
        {
            (lastRow, lastColumn) = spill;
        }

        for (int row = 9; row <= lastRow; row++)
        {
            for (int column = 25; column <= lastColumn; column++)
            {
                CellValue value = main[row, column].Value;
                string text = value.ToString();

                if (value.IsEmpty == true)
                {
                    text = "0";
                }

                items.Add(text);
            }
        }

        Assert.Equal(expected, string.Join(", ", items));
    }
}