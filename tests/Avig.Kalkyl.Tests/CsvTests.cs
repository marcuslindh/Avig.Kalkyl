using System.Globalization;
using System.Text;

namespace Avig.Kalkyl.Tests;

/// <summary>Reading CSV files into a sheet and writing a sheet as CSV, as RFC 4180 and Excel's From Text/CSV do.</summary>
public class CsvTests
{
    private static Worksheet Sheet(out Workbook book)
    {
        book = Workbook.Create();
        book.Culture = CultureInfo.GetCultureInfo("en-US");
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        return sheet;
    }

    private static async Task<Worksheet> ImportAsync(string csv, CsvOptions? options = null)
    {
        Worksheet sheet = Sheet(out _);
        using MemoryStream input = new(Encoding.UTF8.GetBytes(csv));

        Assert.True((await sheet.ImportCsvAsync(input, options)).IsSuccess(out _, out _));

        return sheet;
    }

    private static async Task<string> ExportAsync(Worksheet sheet, CsvOptions? options = null)
    {
        using MemoryStream output = new();
        await sheet.ExportCsvAsync(output, options);

        return Encoding.UTF8.GetString(output.ToArray());
    }

    [Fact]
    public async Task Quoted_fields_hold_separators_quotes_and_line_breaks()
    {
        Worksheet sheet = await ImportAsync("Name,Note\r\n\"Doe, Jane\",\"She said \"\"hi\"\"\"\n\"two\r\nlines\",x\rlast,");

        Assert.Equal("Doe, Jane", sheet["A2"].Value.ToString());
        Assert.Equal("She said \"hi\"", sheet["B2"].Value.ToString());
        Assert.Equal("two\r\nlines", sheet["A3"].Value.ToString());
        Assert.Equal("x", sheet["B3"].Value.ToString());
        Assert.Equal("last", sheet["A4"].Value.ToString());
        Assert.True(sheet["B4"].IsEmpty);
        Assert.Equal(4, sheet.RowCount);
    }

    [Fact]
    public async Task Numbers_dates_percentages_and_logical_values_become_values()
    {
        Worksheet sheet = await ImportAsync("12.5,-3,1e3,2026-12-04,2026-12-04 13:45,12%,7.5%,true,FALSE,00123,1234567890123456,=SUM(A1:B1),12/4/2026, 42 ");

        Assert.True(sheet["A1"].TryGetNumber(out double number) && number == 12.5);
        Assert.True(sheet["B1"].TryGetNumber(out number) && number == -3);
        Assert.True(sheet["C1"].TryGetNumber(out number) && number == 1000);
        Assert.True(sheet["D1"].TryGetDate(out DateTime date) && date == new DateTime(2026, 12, 4));
        Assert.True(sheet["E1"].TryGetDate(out date) && date == new DateTime(2026, 12, 4, 13, 45, 0));
        Assert.True(sheet["F1"].TryGetNumber(out number) && number == 0.12);
        Assert.Equal("0%", sheet["F1"].Style.NumberFormat);
        Assert.True(sheet["G1"].TryGetNumber(out number) && Math.Abs(number - 0.075) < 1e-12);
        Assert.Equal("0.00%", sheet["G1"].Style.NumberFormat);
        Assert.True(sheet["H1"].TryGetBool(out bool logical) && logical);
        Assert.True(sheet["I1"].TryGetBool(out logical) && logical == false);
        Assert.Equal("00123", sheet["J1"].Value.ToString());
        Assert.Equal("1234567890123456", sheet["K1"].Value.ToString());
        Assert.Null(sheet["L1"].Formula);
        Assert.Equal("=SUM(A1:B1)", sheet["L1"].Value.ToString());
        Assert.True(sheet["M1"].TryGetDate(out date) && date == new DateTime(2026, 12, 4));
        Assert.True(sheet["N1"].TryGetNumber(out number) && number == 42);
    }

    [Fact]
    public async Task The_separator_is_found_from_the_first_line_and_the_culture_reads_numbers()
    {
        CsvOptions swedish = new() { Culture = CultureInfo.GetCultureInfo("sv-SE") };

        Worksheet semicolons = await ImportAsync("Belopp;Datum\n1,5;2026-01-31", swedish);
        Worksheet tabs = await ImportAsync("a\tb,c\td");
        Worksheet asText = await ImportAsync("1,2", new CsvOptions { DetectTypes = false, Start = new CellAddress(2, 1) });

        Assert.True(semicolons["A2"].TryGetNumber(out double number) && number == 1.5);
        Assert.Equal("b,c", tabs["B1"].Value.ToString());
        Assert.Equal("1", asText["B3"].Value.ToString());
        Assert.Equal(CellKind.Text, asText["C3"].Kind);
    }

    [Fact]
    public async Task A_sheet_is_written_as_Excel_writes_CSV()
    {
        Worksheet sheet = Sheet(out _);
        sheet["A1"] = "Name";
        sheet["B1"] = "Amount";
        sheet["A2"] = "Doe, Jane";
        sheet["B2"] = 0.1 + 0.2;
        sheet["A3"] = "He said \"no\"";
        sheet["B3"] = new DateTime(2026, 12, 4);
        sheet["C4"] = true;
        sheet["A5"] = Cell.FromFormula("=B2*2", 0.6);

        string csv = await ExportAsync(sheet);

        Assert.Equal("Name,Amount,\r\n\"Doe, Jane\",0.3,\r\n\"He said \"\"no\"\"\",2026-12-04,\r\n,,TRUE\r\n0.6,,\r\n", csv.TrimStart('﻿'));
        Assert.StartsWith("﻿", csv);
    }

    [Fact]
    public async Task A_comma_culture_writes_semicolons_and_formulas_can_be_escaped()
    {
        Worksheet sheet = Sheet(out _);
        sheet["A1"] = 1.5;
        sheet["B1"] = "=cmd";
        sheet["C1"] = "-2";

        string csv = await ExportAsync(sheet, new CsvOptions { Culture = CultureInfo.GetCultureInfo("sv-SE"), EscapeFormulas = true, Encoding = new UTF8Encoding(false) });

        Assert.Equal("1,5;'=cmd;'-2\r\n", csv);
    }

    [Fact]
    public async Task What_is_written_reads_back_the_same()
    {
        Worksheet sheet = Sheet(out _);
        sheet["A1"] = "Text with\nline break";
        sheet["B1"] = 1234.5678;
        sheet["C1"] = new DateTime(2026, 2, 3, 4, 5, 6);
        sheet["D1"] = " padded ";
        string csv = await ExportAsync(sheet);

        Worksheet back = await ImportAsync(csv);

        Assert.Equal(sheet["A1"].Value, back["A1"].Value);
        Assert.Equal(sheet["B1"].Value, back["B1"].Value);
        Assert.Equal(sheet["C1"].Value, back["C1"].Value);
        Assert.Equal(" padded ", back["D1"].Value.ToString());
    }

    [Fact]
    public async Task Too_long_fields_too_many_columns_and_missing_files_are_results()
    {
        Worksheet sheet = Sheet(out Workbook book);
        using MemoryStream longField = new(Encoding.UTF8.GetBytes(new string('x', CellValue.MaxTextLength + 1)));
        using MemoryStream wide = new(Encoding.UTF8.GetBytes(new string(',', CellAddress.MaxColumns)));
        KalkylLimits limits = new() { MaxCells = 3 };

        book.Limits = limits;
        using MemoryStream many = new(Encoding.UTF8.GetBytes("1,2\n3,4"));

        Result tooLong = await sheet.ImportCsvAsync(longField);
        Result tooWide = await sheet.ImportCsvAsync(wide);
        Result tooMany = await sheet.ImportCsvAsync(many);
        Result missing = await sheet.ImportCsvAsync(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"), "none.csv"));

        Assert.False(tooLong.IsSuccess(out _, out ResultStatus status));
        Assert.Equal(ResultStatus.Invalid, status);
        Assert.False(tooWide.IsSuccess(out _, out status));
        Assert.Equal(ResultStatus.Invalid, status);
        Assert.False(tooMany.IsSuccess(out string? error, out _));
        Assert.Equal(KalkylErrorKind.TooLarge, tooMany.ErrorKind());
        Assert.Contains("the limit set in KalkylLimits.", error);
        Assert.Equal(KalkylErrorKind.NotFound, missing.ErrorKind());
    }
}
