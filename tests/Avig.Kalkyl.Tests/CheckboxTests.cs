using System.IO.Compression;
using System.Xml.Linq;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Excel 365's checkboxes in cells. The answer key is Excel 365 via COM: Range.CellControl.SetCheckbox
/// wrote the parts these tests expect (the xf with xfComplement and the feature property bags), and
/// Excel opened the files written here (new, by the writer, an opened file without bags and Excel's
/// own file with them) without repair, with CellControl.Type 2 and the values in every checkbox cell.
/// </summary>
public class CheckboxTests
{
    private const string Complement = "<extLst><ext uri=\"{C7286773-470A-42A8-94C5-96B5CB345126}\" xmlns:xfpb=\"http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag\"><xfpb:xfComplement i=\"0\" /></ext></extLst>";

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static int Parts(Stream stream, string folder)
    {
        stream.Position = 0;
        using ZipArchive archive = new(stream, ZipArchiveMode.Read, true);

        return archive.Entries.Count(entry => entry.FullName.StartsWith(folder, StringComparison.Ordinal) == true);
    }

    [Fact]
    public async Task Checkboxes_are_written_as_Excel_writes_them_and_read_back()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.Of(true).Checkbox();
        sheet["A2"] = Cell.Of(false).Checkbox();
        sheet["A3"] = true;

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        Assert.Contains(Complement, TestFiles.ReadPart(file, "xl/styles.xml"));
        Assert.Equal(FeaturePropertyBags.NewPart.Replace("\r\n", "\n", StringComparison.Ordinal), TestFiles.ReadPart(file, "xl/featurePropertyBag/featurePropertyBag.xml").Replace("\r\n", "\n", StringComparison.Ordinal));
        Assert.Contains("relationships/FeaturePropertyBag\" Target=\"featurePropertyBag/featurePropertyBag.xml\"", TestFiles.ReadPart(file, "xl/_rels/workbook.xml.rels"));
        Assert.Contains("PartName=\"/xl/featurePropertyBag/featurePropertyBag.xml\" ContentType=\"application/vnd.ms-excel.featurepropertybag+xml\"", TestFiles.ReadPart(file, "[Content_Types].xml"));

        file.Position = 0;
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Assert.True(opened.Sheets[0]["A1"].Style.Checkbox);
        Assert.True(opened.Sheets[0]["A2"].Style.Checkbox);
        Assert.False(opened.Sheets[0]["A3"].Style.Checkbox);
        Assert.Equal((CellValue)false, opened.Sheets[0]["A2"].Value);
    }

    [Fact]
    public async Task The_writer_and_the_reader_take_checkboxes()
    {
        await using MemoryStream written = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync([Cell.Of(true).Checkbox(), Cell.Of(true).Checkbox().Bold()]);
            await sheet.WriteRowAsync([true]);
        });

        Assert.Empty(TestFiles.Validate(written));
        Assert.Contains("rIdBags", TestFiles.ReadPart(written, "xl/_rels/workbook.xml.rels"));
        List<Row> rows = await TestFiles.ReadRowsAsync(written);
        Assert.True(rows[0][0].Style.Checkbox);
        Assert.True(rows[0][1].Style.Checkbox);
        Assert.True(rows[0][1].Style.Bold);
        Assert.False(rows[1][0].Style.Checkbox);
    }

    [Fact]
    public async Task An_opened_file_gets_the_part_or_keeps_its_own()
    {
        Workbook plain = Workbook.Create();
        Assert.True(plain.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        using MemoryStream first = await SaveAsync(plain);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        opened.Sheets[0]["B1"] = Cell.Of(true).Checkbox();

        using MemoryStream second = await SaveAsync(opened);
        Assert.Empty(TestFiles.Validate(second));
        Assert.Contains(Complement, TestFiles.ReadPart(second, "xl/styles.xml"));
        Assert.Contains("relationships/FeaturePropertyBag", TestFiles.ReadPart(second, "xl/_rels/workbook.xml.rels"));

        // The file now has bags with a checkbox: a new checkbox format uses them, and no second part is made.
        second.Position = 0;
        Assert.True((await Workbook.OpenAsync(second)).IsSuccess(out Workbook? again));
        Assert.True(again.Sheets[0]["B1"].Style.Checkbox);
        again.Sheets[0]["B2"] = Cell.Of(false).Checkbox().Italic();
        using MemoryStream third = await SaveAsync(again);
        Assert.Empty(TestFiles.Validate(third));
        Assert.Equal(1, Parts(third, "xl/featurePropertyBag/"));
        Assert.Equal(TestFiles.ReadPart(second, "xl/featurePropertyBag/featurePropertyBag.xml"), TestFiles.ReadPart(third, "xl/featurePropertyBag/featurePropertyBag.xml"));
        third.Position = 0;
        Assert.True((await Workbook.OpenAsync(third)).IsSuccess(out Workbook? last));
        Assert.True(last.Sheets[0]["B2"].Style.Checkbox);
        Assert.True(last.Sheets[0]["B2"].Style.Italic);
    }

    [Fact]
    public void A_checkbox_is_added_to_bags_without_one_and_found_in_them()
    {
        // Bags of some other feature: a complement that leads elsewhere, then the XFComplements bag.
        XDocument document = XDocument.Parse("""
            <FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Other"/><bag type="XFComplement"><bagId k="Other">0</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>1</bagId></a></bag><bag type="After"><bagId k="Mapper">2</bagId></bag></FeaturePropertyBags>
            """);

        Assert.Empty(FeaturePropertyBags.CheckboxComplements(document));
        int index = FeaturePropertyBags.AddCheckbox(document);

        Assert.Equal(1, index);
        Assert.Equal([1], FeaturePropertyBags.CheckboxComplements(document));
        string xml = document.ToString(SaveOptions.DisableFormatting);
        Assert.Contains("<bag type=\"Checkbox\" /><bag type=\"XFControls\"><bagId k=\"CellControl\">2</bagId></bag><bag type=\"XFComplement\"><bagId k=\"XFControls\">3</bagId></bag><bag type=\"XFComplements\"", xml);
        Assert.Contains("<a k=\"MappedFeaturePropertyBags\"><bagId>1</bagId><bagId>4</bagId></a>", xml);
        Assert.Contains("<bag type=\"After\"><bagId k=\"Mapper\">5</bagId></bag>", xml);

        XDocument empty = XDocument.Parse("<FeaturePropertyBags xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag\"/>");
        Assert.Equal(0, FeaturePropertyBags.AddCheckbox(empty));
        Assert.Equal([0], FeaturePropertyBags.CheckboxComplements(empty));
    }
}
