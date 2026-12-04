using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Sheet protection and the locked and hidden cells it protects. Excel 365 (via COM) took the
/// files written this way: the right password unprotected the sheet and a wrong one was refused,
/// and the allowed actions, the unlocked cells and the hidden formulas read back as set.
/// </summary>
public class ProtectionTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    [Fact]
    public async Task A_protected_sheet_is_written_as_Excel_writes_it()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Locked";
        sheet["A2"] = Cell.Of(5).Unlock();
        sheet["A3"] = Cell.FromFormula("=A2*2").WithStyle(new Style { HideFormula = true });
        SheetProtection protection = new() { Password = "secret", FormatCells = true, InsertRows = true, Sort = true, SelectLockedCells = false };

        sheet.Protection = protection;
        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Matches("</sheetData><sheetProtection algorithmName=\"SHA-512\" hashValue=\"[A-Za-z0-9+/=]{88}\" saltValue=\"[A-Za-z0-9+/=]{24}\" spinCount=\"100000\" sheet=\"1\" objects=\"1\" scenarios=\"1\" formatCells=\"0\" insertRows=\"0\" selectLockedCells=\"1\" sort=\"0\" />", xml);
        string styles = TestFiles.ReadPart(file, "xl/styles.xml");
        Assert.Contains("applyProtection=\"1\"><protection locked=\"0\" /></xf>", styles);
        Assert.Contains("applyProtection=\"1\"><protection hidden=\"1\" /></xf>", styles);

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Assert.True(opened.Sheets[0]["A2"].Style.Unlocked);
        Assert.True(opened.Sheets[0]["A3"].Style.HideFormula);
        Assert.False(opened.Sheets[0]["A1"].Style.Unlocked);
    }

    [Fact]
    public async Task Without_a_password_and_with_everything_allowed()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync(["Locked", Cell.Of(5).Unlock()]);
            sheet.Protect(new SheetProtection
            {
                FormatCells = true,
                FormatColumns = true,
                FormatRows = true,
                InsertColumns = true,
                InsertRows = true,
                InsertHyperlinks = true,
                DeleteColumns = true,
                DeleteRows = true,
                Sort = true,
                AutoFilter = true,
                PivotTables = true,
                EditObjects = true,
                EditScenarios = true,
                SelectUnlockedCells = false,
            });
        });

        Assert.Empty(TestFiles.Validate(file));
        Assert.Contains("</sheetData><sheetProtection sheet=\"1\" formatCells=\"0\" formatColumns=\"0\" formatRows=\"0\" insertColumns=\"0\" insertRows=\"0\" insertHyperlinks=\"0\" deleteColumns=\"0\" deleteRows=\"0\" sort=\"0\" autoFilter=\"0\" pivotTables=\"0\" selectUnlockedCells=\"1\" />", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public void The_password_hash_is_Excels()
    {
        // Excel accepted the hashes written this way (via COM: the right password unprotected the
        // sheet, a wrong one was refused). Here: the rounds start from SHA-512 of salt and password.
        byte[] salt = [.. Enumerable.Range(0, 16).Select(value => (byte)value)];

        string hash = Convert.ToBase64String(ProtectionXml.Hash("Hemligt åäö 1", salt, ProtectionXml.SpinCount));

        Assert.Equal(88, hash.Length);
        Assert.Equal(hash, Convert.ToBase64String(ProtectionXml.Hash("Hemligt åäö 1", salt, ProtectionXml.SpinCount)));
        Assert.NotEqual(hash, Convert.ToBase64String(ProtectionXml.Hash("Hemligt åäö 2", salt, ProtectionXml.SpinCount)));
        Assert.Equal(Convert.ToBase64String(System.Security.Cryptography.SHA512.HashData([.. salt, .. System.Text.Encoding.Unicode.GetBytes("x")])), Convert.ToBase64String(ProtectionXml.Hash("x", salt, 0)));
    }

    [Fact]
    public async Task New_protection_replaces_the_files_and_null_takes_it_away()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("T").IsSuccess(out Worksheet? other));
        sheet.Protection = new SheetProtection { Password = "a" };

        other.Protection = new SheetProtection();
        using MemoryStream first = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));

        opened.Sheets[0].Protection = new SheetProtection { Sort = true };

        opened.Sheets[1].Protection = null;
        using MemoryStream second = await SaveAsync(opened);

        Assert.Contains("<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\" sort=\"0\" />", TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml"));
        Assert.DoesNotContain("sheetProtection", TestFiles.ReadPart(second, "xl/worksheets/sheet2.xml"));
        Assert.Empty(TestFiles.Validate(second));
        Assert.Throws<ArgumentException>(() => new SheetProtection { Password = string.Empty });
    }

    [Fact]
    public async Task A_protected_workbook_is_written_before_the_book_views()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        WorkbookProtection protection = new() { Password = "secret" };

        book.Protection = protection;
        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        Assert.Matches("<workbookProtection workbookAlgorithmName=\"SHA-512\" workbookHashValue=\"[A-Za-z0-9+/=]{88}\" workbookSaltValue=\"[A-Za-z0-9+/=]{24}\" workbookSpinCount=\"100000\" lockStructure=\"1\" /><bookViews>", TestFiles.ReadPart(file, "xl/workbook.xml"));
        Assert.Throws<ArgumentException>(() => new WorkbookProtection { Password = new string('x', 256) });
    }

    [Fact]
    public async Task The_streaming_writer_protects_the_workbook()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            WorkbookProtection protection = new() { LockWindows = true };

            writer.Protection = protection;
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync([1]);
        });

        Assert.Empty(TestFiles.Validate(file));
        Assert.Contains("<workbookProtection lockStructure=\"1\" lockWindows=\"1\" /><bookViews>", TestFiles.ReadPart(file, "xl/workbook.xml"));
    }

    [Fact]
    public async Task An_opened_workbook_keeps_its_protection_until_it_is_set()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        WorkbookProtection protection = new() { Password = "a" };

        book.Protection = protection;
        using MemoryStream first = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        opened.Sheets[0]["A1"] = 2;

        using MemoryStream kept = await SaveAsync(opened);
        opened.Protection = null;
        using MemoryStream removed = await SaveAsync(opened);
        opened.Protection = new WorkbookProtection();
        using MemoryStream replaced = await SaveAsync(opened);

        Assert.Equal(TestFiles.ReadPart(first, "xl/workbook.xml").Split("<workbookProtection")[1].Split("/>")[0], TestFiles.ReadPart(kept, "xl/workbook.xml").Split("<workbookProtection")[1].Split("/>")[0]);
        Assert.DoesNotContain("workbookProtection", TestFiles.ReadPart(removed, "xl/workbook.xml"));
        Assert.Contains("<workbookProtection lockStructure=\"1\" /><bookViews>", TestFiles.ReadPart(replaced, "xl/workbook.xml"));
        Assert.Empty(TestFiles.Validate(replaced));
    }
}