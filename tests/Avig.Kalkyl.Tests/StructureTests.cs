using System.IO.Compression;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Inserting and deleting rows and columns. The formulas after each change are what Excel 365
/// (via COM) gave for the same formulas and the same Insert or Delete, 2026-12-04; Excel's @ of
/// implicit intersection in a legacy formula is left out.
/// </summary>
public class StructureTests
{
    private static readonly (string Sheet, string Cell, string Formula)[] Formulas =
    [
        ("Calc", "A1", "=Data!A1"),
        ("Calc", "A2", "=Data!A3"),
        ("Calc", "A3", "=Data!A5"),
        ("Calc", "A4", "=SUM(Data!A1:A10)"),
        ("Calc", "A5", "=SUM(Data!A3:A4)"),
        ("Calc", "A6", "=SUM(Data!A2:A3)"),
        ("Calc", "A7", "=Data!$B$4"),
        ("Calc", "A8", "=SUM(Data!B:B)"),
        ("Calc", "A9", "=SUM(Data!2:4)"),
        ("Calc", "A10", "=Data!C2+Data!D5"),
        ("Calc", "A11", "=SUM(Data!A2:D2)"),
        ("Calc", "A12", "=INDEX(Data!A1:E10,2,2)"),
        ("Calc", "A13", "=COUNT(Data!E1:E3)"),
        ("Calc", "A14", "=SUM(Data!B2:C3)"),
        ("Calc", "A15", "=Data!B2:C3"),
        ("Calc", "A16", "=SUM(Data!$A$2:$A$3,Data!D:E)"),
        ("Calc", "A17", "=A1+Data!F9"),
        ("Calc", "A18", "=SUM(Data!3:3)"),
        ("Calc", "A19", "=SUM(Data!C:C)"),
        ("Data", "A20", "=A1"),
        ("Data", "A21", "=A3"),
        ("Data", "A22", "=SUM(A2:A5)"),
        ("Data", "A23", "=$C$3"),
        ("Data", "A24", "=E2"),
        ("Data", "A25", "=SUM(B:C)"),
        ("Data", "A26", "=Calc!A1"),
    ];

    private static Workbook Book(out Worksheet data, out Worksheet calc)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? first));
        Assert.True(book.AddSheet("Calc").IsSuccess(out Worksheet? second));
        data = first;
        calc = second;

        foreach ((string sheet, string cell, string formula) in Formulas)
        {
            Worksheet target = calc;

            if (sheet == "Data")
            {
                target = data;
            }

            target[cell] = Cell.FromFormula(formula);
        }

        return book;
    }

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static List<string> FormulaList(params Worksheet[] sheets)
    {
        List<string> lines = [];

        foreach (Worksheet sheet in sheets)
        {
            for (int row = 0; row < sheet.RowCount; row++)
            {
                for (int column = 0; column < sheet.ColumnCount; column++)
                {
                    if (sheet[row, column].Formula is string formula)
                    {
                        lines.Add(sheet.Name + "|" + new CellAddress(row, column) + "|=" + formula);
                    }
                }
            }
        }

        return [.. lines.Order(StringComparer.Ordinal)];
    }

    [Theory]
    [InlineData("insert-rows", "Calc|A1|=Data!A1;Calc|A10|=Data!C2+Data!D7;Calc|A11|=SUM(Data!A2:D2);Calc|A12|=INDEX(Data!A1:E12,2,2);Calc|A13|=COUNT(Data!E1:E5);Calc|A14|=SUM(Data!B2:C5);Calc|A15|=Data!B2:C5;Calc|A16|=SUM(Data!$A$2:$A$5,Data!D:E);Calc|A17|=A1+Data!F11;Calc|A18|=SUM(Data!5:5);Calc|A19|=SUM(Data!C:C);Calc|A2|=Data!A5;Calc|A3|=Data!A7;Calc|A4|=SUM(Data!A1:A12);Calc|A5|=SUM(Data!A5:A6);Calc|A6|=SUM(Data!A2:A5);Calc|A7|=Data!$B$6;Calc|A8|=SUM(Data!B:B);Calc|A9|=SUM(Data!2:6);Data|A22|=A1;Data|A23|=A5;Data|A24|=SUM(A2:A7);Data|A25|=$C$5;Data|A26|=E2;Data|A27|=SUM(B:C);Data|A28|=Calc!A1")]
    [InlineData("delete-rows", "Calc|A1|=Data!A1;Calc|A10|=Data!#REF!+Data!D3;Calc|A11|=SUM(Data!#REF!);Calc|A12|=INDEX(Data!A1:E8,2,2);Calc|A13|=COUNT(Data!E1:E1);Calc|A14|=SUM(Data!#REF!);Calc|A15|=Data!#REF!;Calc|A16|=SUM(Data!#REF!,Data!D:E);Calc|A17|=A1+Data!F7;Calc|A18|=SUM(Data!#REF!);Calc|A19|=SUM(Data!C:C);Calc|A2|=Data!#REF!;Calc|A3|=Data!A3;Calc|A4|=SUM(Data!A1:A8);Calc|A5|=SUM(Data!A2:A2);Calc|A6|=SUM(Data!#REF!);Calc|A7|=Data!$B$2;Calc|A8|=SUM(Data!B:B);Calc|A9|=SUM(Data!2:2);Data|A18|=A1;Data|A19|=#REF!;Data|A20|=SUM(A2:A3);Data|A21|=#REF!;Data|A22|=#REF!;Data|A23|=SUM(B:C);Data|A24|=Calc!A1")]
    [InlineData("insert-columns", "Calc|A1|=Data!A1;Calc|A10|=Data!D2+Data!E5;Calc|A11|=SUM(Data!A2:E2);Calc|A12|=INDEX(Data!A1:F10,2,2);Calc|A13|=COUNT(Data!F1:F3);Calc|A14|=SUM(Data!C2:D3);Calc|A15|=Data!C2:D3;Calc|A16|=SUM(Data!$A$2:$A$3,Data!E:F);Calc|A17|=A1+Data!G9;Calc|A18|=SUM(Data!3:3);Calc|A19|=SUM(Data!D:D);Calc|A2|=Data!A3;Calc|A3|=Data!A5;Calc|A4|=SUM(Data!A1:A10);Calc|A5|=SUM(Data!A3:A4);Calc|A6|=SUM(Data!A2:A3);Calc|A7|=Data!$C$4;Calc|A8|=SUM(Data!C:C);Calc|A9|=SUM(Data!2:4);Data|A20|=A1;Data|A21|=A3;Data|A22|=SUM(A2:A5);Data|A23|=$D$3;Data|A24|=F2;Data|A25|=SUM(C:D);Data|A26|=Calc!A1")]
    [InlineData("delete-columns", "Calc|A1|=Data!A1;Calc|A10|=Data!#REF!+Data!#REF!;Calc|A11|=SUM(Data!A2:B2);Calc|A12|=INDEX(Data!A1:C10,2,2);Calc|A13|=COUNT(Data!C1:C3);Calc|A14|=SUM(Data!B2:B3);Calc|A15|=Data!B2:B3;Calc|A16|=SUM(Data!$A$2:$A$3,Data!C:C);Calc|A17|=A1+Data!D9;Calc|A18|=SUM(Data!3:3);Calc|A19|=SUM(Data!#REF!);Calc|A2|=Data!A3;Calc|A3|=Data!A5;Calc|A4|=SUM(Data!A1:A10);Calc|A5|=SUM(Data!A3:A4);Calc|A6|=SUM(Data!A2:A3);Calc|A7|=Data!$B$4;Calc|A8|=SUM(Data!B:B);Calc|A9|=SUM(Data!2:4);Data|A20|=A1;Data|A21|=A3;Data|A22|=SUM(A2:A5);Data|A23|=#REF!;Data|A24|=C2;Data|A25|=SUM(B:B);Data|A26|=Calc!A1")]
    public void Formulas_follow_the_cells_as_in_Excel(string operation, string expected)
    {
        Workbook book = Book(out Worksheet data, out Worksheet calc);

        Result result = operation switch
        {
            "insert-rows" => data.InsertRows(2, 2),
            "delete-rows" => data.DeleteRows(1, 2),
            "insert-columns" => data.InsertColumns(1),
            _ => data.DeleteColumns(2, 2),
        };

        Assert.True(result.IsSuccess(out _, out _));
        Assert.Equal(expected.Split(';').Order(StringComparer.Ordinal), FormulaList(calc, data));
    }

    [Fact]
    public async Task Cells_and_row_and_column_settings_move()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "keep";
        sheet["A3"] = Cell.Of(3).Bold();
        sheet["C5"] = 5;
        sheet.SetRowHeight(2, 30);
        sheet.SetRowHidden(4, true);
        sheet.SetColumnWidth(2, 20);
        sheet.GroupRows(2, 3);

        Assert.True(sheet.InsertRows(1, 2).IsSuccess(out _, out _));
        Assert.True(sheet.InsertColumns(0).IsSuccess(out _, out _));

        Assert.Equal((CellValue)"keep", sheet["B1"].Value);
        Assert.Equal((CellValue)3, sheet["B5"].Value);
        Assert.True(sheet["B5"].Style.Bold);
        Assert.Equal((CellValue)5, sheet["D7"].Value);
        Assert.Equal(30, sheet.GetRowHeight(4));
        Assert.True(sheet.IsRowHidden(6));
        Assert.Equal(1, sheet.GetRowOutlineLevel(5));
        Assert.Equal(20, sheet.GetColumnWidth(3));
        Assert.Null(sheet.GetColumnWidth(2));
        Assert.Equal(7, sheet.RowCount);

        Assert.True(sheet.DeleteRows(0, 4).IsSuccess(out _, out _));
        Assert.True(sheet.DeleteColumns(0).IsSuccess(out _, out _));

        Assert.Equal((CellValue)3, sheet["A1"].Value);
        Assert.Equal((CellValue)5, sheet["C3"].Value);
        Assert.True(sheet["A5"].Value.IsEmpty);
        Assert.Equal(3, sheet.RowCount);
        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Names_tables_rules_links_notes_sparklines_and_print_settings_follow()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("T").IsSuccess(out Worksheet? other));
        sheet["A1"] = "Region";
        sheet["B1"] = "Amount";

        for (int row = 1; row <= 4; row++)
        {
            sheet[row, 0] = "R" + row;
            sheet[row, 1] = row * 10;
        }

        Assert.True(sheet.AddTable(new Table("Sales"), "A1:B5").IsSuccess(out _, out _));
        book.DefinedNames.Add(new DefinedName("Total", -1, "S!$B$2:$B$5"));
        other["A1"] = Cell.FromFormula("=SUM(Sales[Amount])+SUM(Total)");
        sheet.AddConditionalFormat("B2:B5", ConditionalFormat.WhenFormula("$B2>S!$B$3", new Style { Bold = true }));
        sheet.AddHyperlink("A4", Hyperlink.ToUrl("https://example.com/"));
        Assert.True(sheet.AddNote("B5", new Note("Last")).IsSuccess(out _, out _));
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "B2:B5"), "D1").IsSuccess(out _, out _));
        Assert.True(other.AddSparklines(new Sparklines(SparklineType.Column, "S!B2:B5"), "C1").IsSuccess(out _, out _));
        sheet.PageSetup = new PageSetup { PrintArea = "A1:B5", RepeatRows = "1:1", RowBreaks = [3] };

        Assert.True(sheet.InsertRows(2, 2).IsSuccess(out _, out _));

        Assert.Equal("A1:B7", book.Tables.Single().Range.ToString());
        Assert.Equal("S!$B$2:$B$7", book.DefinedNames.Single().Formula);
        Assert.Equal(("B2:B7", "$B2>S!$B$5"), (sheet.Extras.ConditionalFormats.Single().Range.ToString(), sheet.Extras.ConditionalFormats.Single().Format.Arguments.Single()));
        Assert.Equal("A6", sheet.Extras.Hyperlinks.Single().Cell.ToString());
        Assert.Equal("B7", sheet.Notes.Single().Cell.ToString());
        Assert.Equal("S!B2:B7 D1", string.Join(", ", sheet.Extras.Sparklines.Single().Items.Select(item => item.Data + " " + item.Cell)));
        Assert.Equal("S!B2:B7", other.Extras.Sparklines.Single().Items.Single().Data);
        Assert.Equal(("A1:B7", "1:1", 5), (sheet.PageSetup!.PrintArea, sheet.PageSetup.RepeatRows, sheet.PageSetup.RowBreaks.Single()));
        await book.RecalculateAsync(RecalculationScope.All);
        Assert.Equal((CellValue)200, other["A1"].Value);

        Assert.True(sheet.DeleteRows(4, 3).IsSuccess(out _, out _));

        Assert.Equal("A1:B4", book.Tables.Single().Range.ToString());
        Assert.Empty(sheet.Notes);
        Assert.Empty(sheet.Extras.Hyperlinks);
        Assert.Empty(sheet.PageSetup!.RowBreaks);
        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Spills_move_with_their_formula()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["B2"] = Cell.FromFormula("=SEQUENCE(3)");
        Assert.True((await book.RecalculateAsync(RecalculationScope.All)).Calculated > 0);

        Assert.True(sheet.InsertRows(0).IsSuccess(out _, out _));

        Assert.Equal((4, 1), sheet.Spills[(2, 1)]);
        Assert.Equal((CellValue)3, sheet["B5"].Value);
    }

    [Fact]
    public void What_cannot_be_done_is_refused_with_the_reason()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "H";
        sheet["A2"] = 1;
        Assert.True(sheet.AddTable(new Table("T"), "A1:A2").IsSuccess(out _, out _));

        Assert.Equal(ResultStatus.Invalid, Status(sheet.DeleteRows(0)));
        Assert.Equal(ResultStatus.Invalid, Status(sheet.DeleteRows(1)));
        sheet[CellAddress.MaxRows - 1, 3] = "bottom";
        Assert.Equal(ResultStatus.Invalid, Status(sheet.InsertRows(5)));
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.InsertRows(-1));
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.DeleteRows(0, 0));

        Assert.True(book.AddSheet("C").IsSuccess(out Worksheet? charts));
        charts["A1"] = 1;
        Assert.True(charts.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("A", "S!A2:A2")] }, "C1:H10").IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.Invalid, Status(sheet.InsertColumns(3)));
        Assert.True(charts.InsertRows(3).IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.Invalid, Status(charts.DeleteRows(0, 11)));
    }

    [Fact]
    public async Task A_sheet_of_a_file_has_its_shared_formulas_written_again()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        using MemoryStream saved = await SaveAsync(book);
        using MemoryStream file = WithSheetData(saved, "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*2</f><v>2</v></c></row><row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/><v>4</v></c></row><row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f t=\"shared\" si=\"0\"/><v>6</v></c></row>");
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        Assert.True(again.InsertRows(1).IsSuccess(out _, out _));
        await opened.RecalculateAsync(RecalculationScope.All);
        using MemoryStream result = await SaveAsync(opened);

        string xml = TestFiles.ReadPart(result, "xl/worksheets/sheet1.xml");
        Assert.DoesNotContain("t=\"shared\"", xml);
        Assert.Equal("A1*2|A3*2|A4*2", string.Join("|", again["B1"].Formula, again["B3"].Formula, again["B4"].Formula));
        Assert.Equal((CellValue)6, again["B4"].Value);
        Assert.Empty(TestFiles.Validate(result));
    }

    [Fact]
    public async Task What_a_file_keeps_over_cells_moves_as_Excel_moves_it()
    {
        // Excel 365 (via COM) made a file with all of this and did the same four changes; these are
        // the refs, formulas and anchors it saved. The file here is made by the package and the parts
        // Avig.Kalkyl has no model for (merged cells, data validation, a link) are put into it.
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 20; row++)
        {
            sheet[row, 0] = row + 1;
            sheet[row, 1] = (row + 1) * 10;
            sheet[row, 2] = "t" + (row + 1);
        }

        sheet.AddConditionalFormat("B2:B20", ConditionalFormat.WhenFormula("$B2>$A2*5", new Style { Background = "#FF0000" }));
        Assert.True(sheet.AddNote("C4", new Note("Note on C4")).IsSuccess(out _, out _));
        Assert.True(sheet.AddNote("C5", new Note("Note on C5")).IsSuccess(out _, out _));
        Assert.True(sheet.AddShape(new Shape(ShapeKind.Rectangle), "J2:L6").IsSuccess(out _, out _));
        Assert.True(sheet.AddChart(new Chart(ChartType.Line) { Series = [new ChartSeries("B", "Data!B2:B12", "Data!A2:A12")] }, "L8:Q18").IsSuccess(out _, out _));
        Assert.True(sheet.AddTable(new Table("Tbl"), "N14:O18").IsSuccess(out _, out _));
        using MemoryStream saved = await SaveAsync(book);
        using MemoryStream file = WithSheetParts(saved, "<mergeCells count=\"3\"><mergeCell ref=\"E2:F3\"/><mergeCell ref=\"E10:G10\"/><mergeCell ref=\"E6:E7\"/></mergeCells>", "<dataValidations count=\"2\"><dataValidation type=\"list\" sqref=\"D2:D12\"><formula1>$C$2:$C$8</formula1></dataValidation><dataValidation type=\"whole\" sqref=\"D15\"><formula1>A15</formula1><formula2>B15</formula2></dataValidation></dataValidations><hyperlinks><hyperlink ref=\"G4\" location=\"Data!A12\" display=\"Go\"/><hyperlink ref=\"F2\" location=\"Data!B3\" display=\"Kept\"/><hyperlink ref=\"F5\" location=\"Data!B3\" display=\"Gone\"/></hyperlinks>");
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        Assert.True(again.InsertRows(2, 2).IsSuccess(out _, out _));
        Assert.True(again.DeleteRows(6).IsSuccess(out _, out _));
        Assert.True(again.InsertColumns(3).IsSuccess(out _, out _));
        Assert.True(again.DeleteColumns(8).IsSuccess(out _, out _));
        using MemoryStream result = await SaveAsync(opened);

        string xml = TestFiles.ReadPart(result, "xl/worksheets/sheet1.xml");
        Assert.Contains("<mergeCells count=\"3\"><mergeCell ref=\"F2:G5\" /><mergeCell ref=\"F11:H11\" /><mergeCell ref=\"F7:F8\" /></mergeCells>", xml);
        Assert.Contains("sqref=\"B2:B21\"", xml);
        Assert.Contains("<formula>$B2&gt;$A2*5</formula>", xml);
        Assert.Contains("sqref=\"E2:E13\"><formula1>$C$2:$C$9</formula1>", xml);
        Assert.Contains("sqref=\"E16\"><formula1>A16</formula1><formula2>B16</formula2>", xml);
        // The link's place moves with its cell, its target stays: Excel never moves the location (checked through COM, 2026-12-08).
        Assert.Contains("<hyperlink ref=\"H6\" location=\"Data!A12\" display=\"Go\" />", xml);
        Assert.Contains("<hyperlink ref=\"G2\" location=\"Data!B3\" display=\"Kept\" />", xml);
        Assert.DoesNotContain("Gone", xml);

        // The note on C5 (row 4, now row 5) went with its row; its box keeps its size.
        string comments = TestFiles.ReadPart(result, "xl/comments1.xml");
        Assert.Contains("ref=\"C6\"", comments);
        Assert.DoesNotContain("ref=\"C7\"", comments);
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(comments, "<comment "));
        Assert.Contains("<x:Row>5</x:Row>", TestFiles.ReadPart(result, "xl/drawings/vmlDrawing1.vml"));

        // The shape over J2:L6 is over J2:L7: a column is inserted before it and one deleted (Excel: from 9,0,1,0 for one at J2).
        string drawing = TestFiles.ReadPart(result, "xl/drawings/drawing1.xml");
        Assert.Contains("<xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>", drawing);
        Assert.Contains("Data!$B$2:$B$13", TestFiles.ReadPart(result, "xl/charts/chart1.xml"));
        Assert.Contains("ref=\"N15:O19\"", TestFiles.ReadPart(result, "xl/tables/table1.xml"));
        Assert.Equal(new CellAddress(5, 2), Assert.Single(again.Notes).Cell);
        Assert.Empty(TestFiles.Validate(result));
    }

    [Fact]
    public async Task The_names_of_an_opened_file_follow_their_cells_when_it_is_saved()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        PageSetup setup = new() { PrintArea = "A1:B2" };

        sheet.PageSetup = setup;
        using MemoryStream saved = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));
        Assert.True(opened.Sheets[0].InsertRows(0, 2).IsSuccess(out _, out _));
        using MemoryStream result = await SaveAsync(opened);

        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">S!$A$3:$B$4</definedName>", TestFiles.ReadPart(result, "xl/workbook.xml"));
    }

    [Fact]
    public async Task Columns_inside_a_table_from_a_file_are_refused()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "H1";
        sheet["B1"] = "H2";
        sheet["A2"] = 1;
        Assert.True(sheet.AddTable(new Table("T"), "A1:B2").IsSuccess(out _, out _));
        using MemoryStream saved = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));

        Result result = opened.Sheets[0].InsertColumns(1);

        Assert.True(result.IsFailure(out string? error, out ResultStatus status));
        Assert.Equal(ResultStatus.Invalid, status);
        Assert.Contains("table 'T'", error);
        Assert.True(opened.Sheets[0].InsertColumns(5).IsSuccess(out _, out _));
    }

    private static readonly string[] AfterHyperlinks = ["<printOptions", "<pageMargins", "<pageSetup", "<headerFooter", "<drawing", "<legacyDrawing", "<tableParts", "<extLst", "</worksheet>"];

    /// <summary>The sheet part with merged cells after sheetData and the rest before the first element that comes after hyperlinks.</summary>
    private static MemoryStream WithSheetParts(MemoryStream package, string merges, string validationsAndLinks)
    {
        MemoryStream copy = new();
        package.Position = 0;
        package.CopyTo(copy);

        using (ZipArchive archive = new(copy, ZipArchiveMode.Update, true))
        {
            ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            string text;

            using (StreamReader reader = new(entry.Open()))
            {
                text = reader.ReadToEnd();
            }

            text = text.Replace("</sheetData>", "</sheetData>" + merges, StringComparison.Ordinal);
            int at = AfterHyperlinks.Select(name => text.IndexOf(name, StringComparison.Ordinal)).Where(index => index >= 0).Min();
            text = text[..at] + validationsAndLinks + text[at..];
            entry.Delete();

            using StreamWriter writer = new(archive.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(text);
        }

        copy.Position = 0;

        return copy;
    }

    [Fact]
    public void A_deleted_reference_is_REF_and_an_area_shrinks()
    {
        FormulaMover.Change delete = new("S", true, 2, -2);

        Assert.Equal("#REF!+A2", FormulaMover.Move("A3+A2", "S", delete));
        Assert.Equal("SUM(A1:A3)", FormulaMover.Move("SUM(A1:A5)", "S", delete));
        Assert.Equal("SUM(A3:A4)", FormulaMover.Move("SUM(A4:A6)", "S", delete));
        Assert.Equal("S!#REF!", FormulaMover.Move("S!A3:B4", "T", delete));
        Assert.Equal("SUM(#REF!)", FormulaMover.Move("SUM(C3#)", "S", delete));
        Assert.Equal("T!A3", FormulaMover.Move("T!A3", "S", delete));
        Assert.Equal("SUM(A:A)", FormulaMover.Move("SUM(A:A)", "S", delete));
        Assert.Equal("SUM(A1:A1048574)", FormulaMover.Move("SUM(A1:A1048576)", "S", delete));
        Assert.Equal("SUM(A1:A1048576)", FormulaMover.Move("SUM(A1:A1048576)", "S", new FormulaMover.Change("S", true, 2, 2)));
    }

    private static MemoryStream WithSheetData(MemoryStream package, string sheetData)
    {
        MemoryStream copy = new();
        package.Position = 0;
        package.CopyTo(copy);

        using (ZipArchive archive = new(copy, ZipArchiveMode.Update, true))
        {
            ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            string text;

            using (StreamReader reader = new(entry.Open()))
            {
                text = reader.ReadToEnd();
            }

            int start = text.IndexOf("<sheetData>", StringComparison.Ordinal);
            int end = text.IndexOf("</sheetData>", StringComparison.Ordinal) + "</sheetData>".Length;
            text = text[..start] + "<sheetData>" + sheetData + "</sheetData>" + text[end..];
            text = text.Replace("<sheetData></sheetData>", string.Empty, StringComparison.Ordinal);
            entry.Delete();

            using StreamWriter writer = new(archive.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(text);
        }

        copy.Position = 0;

        return copy;
    }

    private static ResultStatus Status(Result result)
    {
        Assert.True(result.IsFailure(out string? error, out ResultStatus status), "Expected a failure.");
        Assert.False(string.IsNullOrWhiteSpace(error));

        return status;
    }
}