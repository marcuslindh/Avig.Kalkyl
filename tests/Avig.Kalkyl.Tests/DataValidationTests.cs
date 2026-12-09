using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Data validations. The answer key is the XML Excel 365 wrote via COM for the same rules (the
/// defaults left out, showDropDown="1" for a list without its arrow), and Excel opened the files
/// written here without repair and read each rule's type, operator and formulas back.
/// </summary>
public partial class DataValidationTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    /// <summary>The sheet's dataValidations element without Excel's xr:uid attributes.</summary>
    private static string Validations(MemoryStream file, string part = "xl/worksheets/sheet1.xml")
    {
        string sheet = TestFiles.ReadPart(file, part);
        Match match = ValidationsElement().Match(sheet);
        Assert.True(match.Success, "The sheet has no dataValidations.");

        return match.Value;
    }

    [GeneratedRegex("<dataValidations.*?</dataValidations>", RegexOptions.Singleline)]
    private static partial Regex ValidationsElement();

    private static void AddExcelsRules(Worksheet sheet)
    {
        sheet.AddDataValidation("A1:A10", DataValidation.List("Ja", "Nej", "\"Kanske\""));
        sheet.AddDataValidation("B1", DataValidation.ListFrom("Lists!$A$1:$A$2") with { Alert = ValidationAlert.Warning, ShowDropDown = false });
        sheet.AddDataValidation("C1:C5", DataValidation.Between(ValidationType.WholeNumber, 1, 10) with { AllowBlank = false, InputTitle = "Antal", InputMessage = "Ett heltal 1-10", ErrorTitle = "Fel", ErrorMessage = "Inte mellan 1 och 10" });
        sheet.AddDataValidation("D1", DataValidation.Compare(ValidationType.Number, ComparisonOperator.GreaterThan, 0.5) with { Alert = ValidationAlert.Information });
        sheet.AddDataValidation("E1", DataValidation.Compare(ComparisonOperator.GreaterThanOrEqual, new DateOnly(2025, 12, 9)));
        sheet.AddDataValidation("F1", DataValidation.Compare(ValidationType.Time, ComparisonOperator.LessThan, 0.5));
        sheet.AddDataValidation("G1", DataValidation.Compare(ValidationType.TextLength, ComparisonOperator.LessThanOrEqual, 5) with { ShowErrorMessage = false, ShowInputMessage = false });
        sheet.AddDataValidation("H1", DataValidation.Custom("=H1>LEN(K1)"));
        sheet.AddDataValidation("I1", DataValidation.NotBetween(ValidationType.WholeNumber, "$K$1", "$K$2"));
        sheet.AddDataValidation("J1", DataValidation.Compare(ValidationType.Number, ComparisonOperator.NotEqual, 3));
    }

    [Fact]
    public async Task Rules_are_written_as_Excel_writes_them()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("Lists").IsSuccess(out Worksheet? lists));
        lists["A1"] = "Red";
        lists["A2"] = "Green";
        AddExcelsRules(sheet);

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = Validations(file);
        Assert.StartsWith("<dataValidations count=\"10\">", xml);

        // Excel's own XML for the same rules, but for its xr:uid and its x12ac copy of the list.
        Assert.Contains("<dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A1:A10\"><formula1>\"Ja,Nej,\"\"Kanske\"\"\"</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"list\" errorStyle=\"warning\" allowBlank=\"1\" showDropDown=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"B1\"><formula1>Lists!$A$1:$A$2</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"whole\" showInputMessage=\"1\" showErrorMessage=\"1\" errorTitle=\"Fel\" error=\"Inte mellan 1 och 10\" promptTitle=\"Antal\" prompt=\"Ett heltal 1-10\" sqref=\"C1:C5\"><formula1>1</formula1><formula2>10</formula2></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"decimal\" errorStyle=\"information\" operator=\"greaterThan\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"D1\"><formula1>0.5</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"date\" operator=\"greaterThanOrEqual\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"E1\"><formula1>46000</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"time\" operator=\"lessThan\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"F1\"><formula1>0.5</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"textLength\" operator=\"lessThanOrEqual\" allowBlank=\"1\" sqref=\"G1\"><formula1>5</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"custom\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"H1\"><formula1>H1&gt;LEN(K1)</formula1></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"whole\" operator=\"notBetween\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"I1\"><formula1>$K$1</formula1><formula2>$K$2</formula2></dataValidation>", xml);
        Assert.Contains("<dataValidation type=\"decimal\" operator=\"notEqual\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"J1\"><formula1>3</formula1></dataValidation>", xml);

        // dataValidations comes after conditionalFormatting and before hyperlinks in the schema.
        Workbook again = Workbook.Create();
        Assert.True(again.AddSheet("S").IsSuccess(out Worksheet? ordered));
        ordered["A1"] = "x";
        ordered.AddConditionalFormat("A1", ConditionalFormat.DataBar("#638EC6"));
        ordered.AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/"));
        ordered.AddDataValidation("A1", DataValidation.List("a"));
        using MemoryStream orderedFile = await SaveAsync(again);
        Assert.Empty(TestFiles.Validate(orderedFile));
    }

    [Fact]
    public async Task The_writer_writes_the_same_rules()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            sheet.AddDataValidation("A1:A10", DataValidation.List("Ja", "Nej"));
            await sheet.WriteRowAsync(["Ja"]);
            sheet.AddDataValidation("C1:C5", DataValidation.Between(ValidationType.WholeNumber, 1, 10) with { AllowBlank = false });
        });

        Assert.Empty(TestFiles.Validate(file));
        Assert.Equal("<dataValidations count=\"2\"><dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A1:A10\"><formula1>\"Ja,Nej\"</formula1></dataValidation><dataValidation type=\"whole\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"C1:C5\"><formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>", Validations(file));
    }

    [Fact]
    public async Task Rules_added_to_an_opened_file_go_after_its_own()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        sheet.AddDataValidation("A1", DataValidation.List("a", "b"));
        using MemoryStream first = await SaveAsync(book);

        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        opened.Sheets[0].AddDataValidation("B1:B3", DataValidation.Custom("ISNUMBER(B1)"));
        using MemoryStream second = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(second));
        string xml = Validations(second);
        Assert.StartsWith("<dataValidations count=\"2\"><dataValidation type=\"list\"", xml);
        Assert.Contains("sqref=\"A1\"><formula1>\"a,b\"</formula1>", xml);
        Assert.EndsWith("sqref=\"B1:B3\"><formula1>ISNUMBER(B1)</formula1></dataValidation></dataValidations>", xml);
        Assert.Single(ValidationsElement().Matches(TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml")));

        // Rows inserted later move both, the file's in the saver and the model's in the model.
        Assert.True((await Workbook.OpenAsync(second)).IsSuccess(out Workbook? third));
        third.Sheets[0].AddDataValidation("D1", DataValidation.Custom("D1>B2"));
        Assert.True(third.Sheets[0].InsertRows(0, 2).IsSuccess(out _, out _));
        using MemoryStream moved = await SaveAsync(third);
        string movedXml = Validations(moved);
        Assert.Contains("sqref=\"A3\"><formula1>\"a,b\"</formula1>", movedXml);
        Assert.Contains("sqref=\"B3:B5\"><formula1>ISNUMBER(B3)</formula1>", movedXml);
        Assert.Contains("sqref=\"D3\"><formula1>D3&gt;B4</formula1>", movedXml);
    }

    [Fact]
    public async Task Rules_follow_rows_sheets_and_copies()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("Lists").IsSuccess(out Worksheet? lists));
        lists["A1"] = "x";
        sheet.AddDataValidation("B2:B4", DataValidation.ListFrom("Lists!$A$1:$A$5"));
        sheet.AddDataValidation("C2", DataValidation.Custom("C2>B2"));
        sheet.AddDataValidation("A9", DataValidation.List("gone"));

        Assert.True(sheet.DeleteRows(8, 1).IsSuccess(out _, out _));
        Assert.True(sheet.InsertRows(0, 1).IsSuccess(out _, out _));
        Assert.True(lists.Rename("Val").IsSuccess(out _, out _));
        Assert.True(sheet.CopyRange("B3:C3", sheet, "E10").IsSuccess(out _, out _));
        Assert.True(book.CopySheet(sheet, "S2").IsSuccess(out _));

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = Validations(file);
        Assert.StartsWith("<dataValidations count=\"3\">", xml);
        Assert.Contains("sqref=\"B3:B5\"><formula1>Val!$A$1:$A$5</formula1>", xml);
        Assert.Contains("sqref=\"C3\"><formula1>C3&gt;B3</formula1>", xml);
        Assert.Contains("sqref=\"F10\"><formula1>F10&gt;E10</formula1>", xml);
        Assert.DoesNotContain("gone", xml);
        Assert.Equal(xml, Validations(file, "xl/worksheets/sheet3.xml"));
    }

    [Fact]
    public void Rules_Excel_would_refuse_are_programming_errors()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        Assert.Throws<ArgumentException>(() => DataValidation.List("a,b"));
        Assert.Throws<ArgumentException>(() => DataValidation.List());
        Assert.Throws<ArgumentException>(() => DataValidation.List(new string('x', 256)));
        Assert.Throws<ArgumentException>(() => DataValidation.Custom(" "));
        Assert.Throws<ArgumentOutOfRangeException>(() => DataValidation.Compare(ValidationType.Number, ComparisonOperator.Equal, double.NaN));
        Assert.Throws<ArgumentOutOfRangeException>(() => DataValidation.Compare((ValidationType)99, ComparisonOperator.Equal, 1));
        Assert.Throws<ArgumentException>(() => sheet.AddDataValidation("A1", DataValidation.List("a") with { InputTitle = new string('t', 33) }));
        Assert.Throws<ArgumentException>(() => sheet.AddDataValidation("A1", DataValidation.List("a") with { ErrorMessage = new string('e', 226) }));
        sheet.AddDataValidation("A1", DataValidation.List("a") with { ErrorMessage = new string('e', 225), InputMessage = new string('i', 255) });
    }
}
