using System.Xml;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Shared strings in new files, as Excel writes text: each text once in xl/sharedStrings.xml and the
/// cells pointing to it. Excel opened the files written here and read every value back.
/// </summary>
public class SharedStringTests
{
    [Fact]
    public async Task The_writer_puts_each_text_in_the_shared_strings_once()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");

            for (int row = 0; row < 3; row++)
            {
                await sheet.WriteRowAsync(["Stockholm", " padded ", row, Cell.FromFormula("\"formula text\"", "formula text")]);
            }
        });

        Assert.Empty(TestFiles.Validate(file));
        string shared = TestFiles.ReadPart(file, "xl/sharedStrings.xml");
        Assert.Contains("<sst count=\"6\" uniqueCount=\"2\" xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">", shared);
        Assert.EndsWith("><si><t xml:space=\"preserve\">Stockholm</t></si><si><t xml:space=\"preserve\"> padded </t></si></sst>", shared);
        string sheetXml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<c r=\"A3\" t=\"s\"><v>0</v></c><c r=\"B3\" t=\"s\"><v>1</v></c>", sheetXml);
        Assert.Contains("t=\"str\"", sheetXml);

        List<Row> rows = await TestFiles.ReadRowsAsync(file);
        Assert.True(rows[2].TryGetText(1, out string? padded));
        Assert.Equal(" padded ", padded);
        file.Position = 0;
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));
        Assert.Equal((CellValue)"Stockholm", book.Sheets[0]["A2"].Value);
    }

    [Fact]
    public async Task Without_shared_strings_the_text_goes_into_the_cells()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            writer.SharedStrings = false;
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync(["Stockholm"]);
            Assert.Throws<InvalidOperationException>(() => writer.SharedStrings = true);
        });

        Assert.Contains("t=\"inlineStr\"", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        Assert.DoesNotContain("sharedStrings", TestFiles.ReadPart(file, "[Content_Types].xml"));
    }

    [Fact]
    public async Task A_new_workbook_from_the_document_model_shares_its_text_too()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Same";
        sheet["A2"] = "Same";
        sheet["A3"] = Cell.FromRichText(new RichText(new RichTextRun("rich") { Bold = true }));

        using MemoryStream file = new();
        await book.SaveAsync(file);

        Assert.Empty(TestFiles.Validate(file));
        Assert.Contains("count=\"2\" uniqueCount=\"1\"", TestFiles.ReadPart(file, "xl/sharedStrings.xml"));
        Assert.Contains("Target=\"sharedStrings.xml\"", TestFiles.ReadPart(file, "xl/_rels/workbook.xml.rels"));
        Assert.Contains("<c r=\"A3\" t=\"inlineStr\"><is><r>", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));

        // Saved again from the opened file, the file's table is kept and a new text goes into its cell.
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        opened.Sheets[0]["B1"] = "New";
        using MemoryStream again = new();
        await opened.SaveAsync(again);
        Assert.Empty(TestFiles.Validate(again));
        Assert.Contains("<c r=\"A1\" t=\"s\"><v>0</v></c>", TestFiles.ReadPart(again, "xl/worksheets/sheet1.xml"));
        Assert.Contains("<c r=\"B1\" t=\"inlineStr\">", TestFiles.ReadPart(again, "xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public async Task A_full_table_leaves_the_rest_of_the_text_in_the_cells()
    {
        SharedStringTable table = new(maxStrings: 2, maxCharacters: 10);

        Assert.True(table.TryAdd("abc", out int first));
        Assert.True(table.TryAdd("defg", out int second));
        Assert.False(table.TryAdd("more", out _));
        Assert.True(table.TryAdd("abc", out int again));
        Assert.Equal(0, first);
        Assert.Equal(1, second);
        Assert.Equal(0, again);
        Assert.False(new SharedStringTable(maxStrings: 5, maxCharacters: 3).TryAdd("long", out _));

        using MemoryStream stream = new();

        await using (XmlWriter xml = XmlWriter.Create(stream, new XmlWriterSettings { Async = true }))
        {
            await table.WriteAsync(xml);
        }

        Assert.Contains("count=\"3\" uniqueCount=\"2\"", System.Text.Encoding.UTF8.GetString(stream.ToArray()));
    }

    [Fact]
    public async Task A_column_of_repeated_text_makes_a_smaller_file()
    {
        async Task<long> SizeAsync(bool shared)
        {
            await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
            {
                writer.SharedStrings = shared;
                SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");

                for (int row = 0; row < 5000; row++)
                {
                    await sheet.WriteRowAsync(["Stockholms län", "Göteborg och Bohuslän", row]);
                }
            });

            return file.Length;
        }

        Assert.True(await SizeAsync(true) < await SizeAsync(false));
    }
}
