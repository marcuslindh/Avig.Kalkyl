using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// The workbook's properties: docProps/core.xml, app.xml and custom.xml. The answer key is Excel 365 via COM: the
/// parts below are what Excel wrote for a workbook whose properties were set through BuiltinDocumentProperties and
/// CustomDocumentProperties (a whole number became vt:i4, other numbers vt:r8, a date the local midnight in UTC; a
/// name or text over 255 characters was cut, a second property of a name refused). Kalkyl read that file, changed
/// the title, the company, the creation date and three custom properties, and Excel read back exactly that, the
/// sheet list and the other fields of app.xml unchanged; a new workbook's and a streamed workbook's properties
/// read the same in Excel (a 300-character title whole), and the three files opened without repair.
/// </summary>
public class DocumentPropertiesTests
{
    private const string CoreXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:title>Budget 2027</dc:title><dc:subject>Plan</dc:subject><dc:creator>Finance</dc:creator><cp:keywords>budget; plan</cp:keywords><dc:description>Line one</dc:description><cp:lastModifiedBy>Someone</cp:lastModifiedBy><dcterms:created xsi:type=\"dcterms:W3CDTF\">2026-12-09T15:48:45Z</dcterms:created><dcterms:modified xsi:type=\"dcterms:W3CDTF\">2026-12-09T15:48:45Z</dcterms:modified><cp:category>Reports</cp:category><cp:contentStatus>Draft</cp:contentStatus></cp:coreProperties>";

    private const string AppXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size=\"1\" baseType=\"lpstr\"><vt:lpstr>Data</vt:lpstr></vt:vector></TitlesOfParts><Manager>Boss</Manager><Company>Example AB</Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinkBase>https://example.com/</HyperlinkBase><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>";

    private const string Format = "fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\"";

    private const string CustomXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">"
        + "<property " + Format + " pid=\"2\" name=\"Text\"><vt:lpwstr>hello</vt:lpwstr></property>"
        + "<property " + Format + " pid=\"3\" name=\"Whole\"><vt:i4>42</vt:i4></property>"
        + "<property " + Format + " pid=\"4\" name=\"Fraction\"><vt:r8>3.5</vt:r8></property>"
        + "<property " + Format + " pid=\"5\" name=\"Day\"><vt:filetime>2026-12-08T23:00:00Z</vt:filetime></property>"
        + "<property " + Format + " pid=\"6\" name=\"Yes\"><vt:bool>true</vt:bool></property>"
        + "<property " + Format + " pid=\"7\" name=\"Id\"><vt:clsid>{00000000-0000-0000-0000-000000000001}</vt:clsid></property>"
        + "</Properties>";

    /// <summary>A workbook as Excel saves it: Kalkyl's parts with Excel's three properties parts.</summary>
    private static async Task<MemoryStream> ExcelFileAsync(string custom = CustomXml)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Value";
        using MemoryStream plain = new();
        await book.SaveAsync(plain);
        plain.Position = 0;
        List<(string Path, string Content)> parts = [];

        using (ZipArchive archive = new(plain, ZipArchiveMode.Read, true))
        {
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                using StreamReader reader = new(entry.Open(), Encoding.UTF8);
                parts.Add((entry.FullName, reader.ReadToEnd()));
            }
        }

        parts = [.. parts.Where(part => part.Path != "_rels/.rels" && part.Path != "[Content_Types].xml")];
        string contentTypes = TestFiles.ReadPart(plain, "[Content_Types].xml").Replace("</Types>", "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/><Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/><Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/></Types>", StringComparison.Ordinal);
        string relationships = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/><Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/></Relationships>";
        parts.Add(("[Content_Types].xml", contentTypes));
        parts.Add(("_rels/.rels", relationships));
        parts.Add(("docProps/core.xml", CoreXml));
        parts.Add(("docProps/app.xml", AppXml));
        parts.Add(("docProps/custom.xml", custom));
        MemoryStream file = TestFiles.Package([.. parts]);

        if (custom == CustomXml)
        {
            Assert.Empty(TestFiles.Validate(file));
        }

        return file;
    }

    private static async Task<Workbook> OpenAsync(Stream file)
    {
        file.Position = 0;
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));

        return book;
    }

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));

        return stream;
    }

    private static XElement Part(Stream stream, string path)
    {
        return XElement.Parse(TestFiles.ReadPart(stream, path));
    }

    private static bool HasPart(Stream stream, string path)
    {
        stream.Position = 0;
        using ZipArchive archive = new(stream, ZipArchiveMode.Read, true);
        bool found = archive.GetEntry(path) is not null;
        stream.Position = 0;

        return found;
    }

    private static string Child(XElement root, string name)
    {
        return root.Elements().Single(element => element.Name.LocalName == name).Value;
    }

    [Fact]
    public async Task Excels_properties_are_read()
    {
        Workbook book = await OpenAsync(await ExcelFileAsync());
        DocumentProperties properties = book.Properties;

        Assert.Equal("Budget 2027", properties.Title);
        Assert.Equal("Plan", properties.Subject);
        Assert.Equal("Finance", properties.Author);
        Assert.Equal("budget; plan", properties.Keywords);
        Assert.Equal("Line one", properties.Description);
        Assert.Equal("Reports", properties.Category);
        Assert.Equal("Draft", properties.Status);
        Assert.Equal("Someone", properties.LastModifiedBy);
        Assert.Equal("Boss", properties.Manager);
        Assert.Equal("Example AB", properties.Company);
        Assert.Equal("https://example.com/", properties.HyperlinkBase);
        Assert.Equal(new DateTimeOffset(2026, 12, 9, 15, 48, 45, TimeSpan.Zero), properties.Created);
        Assert.Equal(new DateTimeOffset(2026, 12, 9, 15, 48, 45, TimeSpan.Zero), properties.Modified);

        // The class id is not a kind Excel makes: it is not listed, but stays in the file.
        Assert.Equal(["Text", "Whole", "Fraction", "Day", "Yes"], properties.Custom.Select(property => property.Name));
        Assert.Equal(CellValue.Text("hello"), properties.Custom[0].Value);
        Assert.Equal(CellValue.Number(42), properties.Custom[1].Value);
        Assert.Equal(CellValue.Number(3.5), properties.Custom[2].Value);
        Assert.Equal(CellValue.Date(new DateTimeOffset(2026, 12, 8, 23, 0, 0, TimeSpan.Zero).LocalDateTime), properties.Custom[3].Value);
        Assert.Equal(CellValue.Bool(true), properties.Custom[4].Value);
        Assert.True(properties.TryGetCustom("whole", out CellValue whole));
        Assert.Equal(CellValue.Number(42), whole);
    }

    [Fact]
    public async Task An_unchanged_file_keeps_its_parts_as_they_were()
    {
        using MemoryStream file = await ExcelFileAsync();
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["B1"] = 2;
        using MemoryStream saved = await SaveAsync(book);

        Assert.Equal(CoreXml, TestFiles.ReadPart(saved, "docProps/core.xml"));
        Assert.Equal(AppXml, TestFiles.ReadPart(saved, "docProps/app.xml"));
        Assert.Equal(CustomXml, TestFiles.ReadPart(saved, "docProps/custom.xml"));
    }

    [Fact]
    public async Task Only_what_changed_is_written_and_the_rest_of_the_parts_stays()
    {
        Workbook book = await OpenAsync(await ExcelFileAsync());
        DocumentProperties properties = book.Properties;
        properties.Title = "Changed title";
        properties.Company = string.Empty;
        properties.Created = new DateTimeOffset(2020, 1, 2, 4, 4, 5, TimeSpan.FromHours(1));
        Assert.True(properties.RemoveCustom("Whole"));
        Assert.False(properties.RemoveCustom("Missing"));
        properties.SetCustom("fraction", 7.25);
        properties.SetCustom("Added", new DateTime(2027, 3, 15));
        properties.SetCustom("Flag", false);
        using MemoryStream saved = await SaveAsync(book);

        XElement core = Part(saved, "docProps/core.xml");
        Assert.Equal("Changed title", Child(core, "title"));
        Assert.Equal("Someone", Child(core, "lastModifiedBy"));
        Assert.Equal("2020-01-02T03:04:05Z", Child(core, "created"));
        Assert.Equal("2026-12-09T15:48:45Z", Child(core, "modified"));

        // The sheet list and Excel's own fields stay; the company goes.
        XElement app = Part(saved, "docProps/app.xml");
        Assert.Equal(["Application", "DocSecurity", "ScaleCrop", "HeadingPairs", "TitlesOfParts", "Manager", "LinksUpToDate", "SharedDoc", "HyperlinkBase", "HyperlinksChanged", "AppVersion"], app.Elements().Select(element => element.Name.LocalName));

        // A changed property keeps its pid and takes the new name's case, a new one gets the next pid, the class id stays.
        XElement custom = Part(saved, "docProps/custom.xml");
        Assert.Equal(["2:Text", "4:fraction", "5:Day", "6:Yes", "7:Id", "8:Added", "9:Flag"], custom.Elements().Select(property => property.Attribute("pid")!.Value + ":" + property.Attribute("name")!.Value));
        XNamespace types = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
        Assert.Equal(types + "r8", custom.Elements().ElementAt(1).Elements().Single().Name);
        Assert.Equal("7.25", custom.Elements().ElementAt(1).Value);
        Assert.Equal("2026-12-08T23:00:00Z", custom.Elements().ElementAt(2).Value);
        string added = new DateTime(2027, 3, 15, 0, 0, 0, DateTimeKind.Local).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal(added, custom.Elements().ElementAt(5).Value);
        Assert.Equal("false", custom.Elements().ElementAt(6).Value);

        Workbook reopened = await OpenAsync(saved);
        Assert.Equal("Changed title", reopened.Properties.Title);
        Assert.Equal(string.Empty, reopened.Properties.Company);
        Assert.Equal(properties.Created, reopened.Properties.Created);
        Assert.Equal(properties.Custom, reopened.Properties.Custom);
    }

    [Fact]
    public async Task A_new_workbook_gets_the_parts_as_Excel_writes_them()
    {
        Workbook book = Workbook.Create();
        book.AddSheet("Data");
        DocumentProperties properties = book.Properties;
        properties.Title = "Report";
        properties.Author = "Finance";
        properties.Description = "Two\nlines";
        properties.Company = "Example";
        properties.Modified = new DateTimeOffset(2026, 12, 9, 10, 0, 0, TimeSpan.FromHours(1));
        properties.SetCustom("Project", "Budget");
        properties.SetCustom("Version", 3);
        properties.SetCustom("Rate", 0.125);
        properties.SetCustom("Big", 1e20);
        properties.SetCustom("Approved", true);
        using MemoryStream saved = await SaveAsync(book);

        XElement core = Part(saved, "docProps/core.xml");
        Assert.Equal(["title", "creator", "description", "modified"], core.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("2026-12-09T09:00:00Z", Child(core, "modified"));
        Assert.Equal("dcterms:W3CDTF", core.Elements().Last().Attribute(XName.Get("type", "http://www.w3.org/2001/XMLSchema-instance"))!.Value);
        Assert.Equal(["Company"], Part(saved, "docProps/app.xml").Elements().Select(element => element.Name.LocalName));
        XElement custom = Part(saved, "docProps/custom.xml");
        Assert.Equal(["lpwstr", "i4", "r8", "r8", "bool"], custom.Elements().Select(property => property.Elements().Single().Name.LocalName));
        Assert.Equal(["Budget", "3", "0.125", "1E+20", "true"], custom.Elements().Select(property => property.Value));
        Assert.All(custom.Elements(), property => Assert.Equal("{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", property.Attribute("fmtid")!.Value));
        Assert.Contains("Target=\"docProps/custom.xml\"", TestFiles.ReadPart(saved, "_rels/.rels"), StringComparison.Ordinal);

        Workbook reopened = await OpenAsync(saved);
        Assert.Equal("Two\nlines", reopened.Properties.Description);
        Assert.Equal(properties.Modified, reopened.Properties.Modified);
        Assert.Equal(properties.Custom, reopened.Properties.Custom);
    }

    [Fact]
    public async Task Without_properties_no_parts_are_written()
    {
        Workbook book = Workbook.Create();
        book.AddSheet("Data");
        using MemoryStream saved = await SaveAsync(book);

        Assert.False(HasPart(saved, "docProps/core.xml"));
        Assert.False(HasPart(saved, "docProps/app.xml"));
        Assert.False(HasPart(saved, "docProps/custom.xml"));
        Assert.Empty((await OpenAsync(saved)).Properties.Custom);
    }

    [Fact]
    public async Task A_file_without_properties_gets_new_parts_and_relationships()
    {
        Workbook book = Workbook.Create();
        book.AddSheet("Data");
        using MemoryStream plain = await SaveAsync(book);
        Workbook opened = await OpenAsync(plain);
        opened.Properties.Category = "Reports";
        opened.Properties.SetCustom("Reviewed", true);
        using MemoryStream saved = await SaveAsync(opened);

        Assert.Equal("Reports", Child(Part(saved, "docProps/core.xml"), "category"));
        Assert.False(HasPart(saved, "docProps/app.xml"));
        string relationships = TestFiles.ReadPart(saved, "_rels/.rels");
        Assert.Contains("Target=\"xl/workbook.xml\"", relationships, StringComparison.Ordinal);
        Assert.Contains("Target=\"docProps/core.xml\"", relationships, StringComparison.Ordinal);
        Assert.Contains("Target=\"docProps/custom.xml\"", relationships, StringComparison.Ordinal);
        Workbook reopened = await OpenAsync(saved);
        Assert.Equal("Reports", reopened.Properties.Category);
        Assert.True(reopened.Properties.TryGetCustom("Reviewed", out CellValue reviewed));
        Assert.Equal(CellValue.Bool(true), reviewed);
    }

    [Fact]
    public async Task A_broken_part_reads_as_empty_and_is_copied_until_it_changes()
    {
        const string Broken = "<Properties><property name=\"A\">";
        using MemoryStream file = await ExcelFileAsync(Broken);
        Workbook book = await OpenAsync(file);
        Assert.Empty(book.Properties.Custom);
        Assert.Equal("Budget 2027", book.Properties.Title);

        book.Properties.Title = "Other";
        using MemoryStream kept = new();
        await book.SaveAsync(kept);
        Assert.Equal(Broken, TestFiles.ReadPart(kept, "docProps/custom.xml"));

        book.Properties.SetCustom("A", 1);
        using MemoryStream saved = await SaveAsync(book);
        Workbook reopened = await OpenAsync(saved);
        Assert.Equal([new CustomProperty("A", CellValue.Number(1))], reopened.Properties.Custom);
    }

    [Fact]
    public async Task A_deeply_nested_part_is_not_followed_down()
    {
        string deep = "<Properties>" + string.Concat(Enumerable.Repeat("<a>", 5000)) + string.Concat(Enumerable.Repeat("</a>", 5000)) + "</Properties>";
        Workbook book = await OpenAsync(await ExcelFileAsync(deep));

        Assert.Empty(book.Properties.Custom);
        Assert.Equal("Budget 2027", book.Properties.Title);
    }

    [Fact]
    public async Task Values_from_a_file_that_cannot_be_read_are_left_out()
    {
        string custom = "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">"
            + "<property " + Format + " pid=\"2\" name=\"Number\"><vt:r8>many</vt:r8></property>"
            + "<property " + Format + " pid=\"3\" name=\"Old\"><vt:filetime>1600-01-01T00:00:00Z</vt:filetime></property>"
            + "<property " + Format + " pid=\"4\" name=\"Flag\"><vt:bool>maybe</vt:bool></property>"
            + "<property " + Format + " pid=\"5\" name=\"Text\"><vt:lpwstr>one</vt:lpwstr></property>"
            + "<property " + Format + " pid=\"6\" name=\"text\"><vt:lpwstr>two</vt:lpwstr></property>"
            + "<property " + Format + " pid=\"7\" name=\"Big\"><vt:r8>1E+400</vt:r8></property>"
            + "</Properties>";
        Workbook book = await OpenAsync(await ExcelFileAsync(custom));

        Assert.Equal([new CustomProperty("Text", CellValue.Text("one"))], book.Properties.Custom);
    }

    [Fact]
    public async Task Properties_are_added_to_a_file_whose_active_content_is_removed()
    {
        await using MemoryStream file = new ActiveWorkbook().AddVbaProject().AddDataMashup().AddExternalWorkbookLink().Build();
        Workbook book = await OpenAsync(file);
        Assert.True(book.RemoveActiveContent().IsSuccess(out string? error, out _), error);
        book.Properties.Title = "Cleaned";
        book.Properties.SetCustom("Checked", true);
        using MemoryStream saved = await SaveAsync(book);

        Workbook reopened = await OpenAsync(saved);
        Assert.Equal(ActiveContent.None, reopened.ActiveContent);
        Assert.Equal("Cleaned", reopened.Properties.Title);
        Assert.Equal([new CustomProperty("Checked", CellValue.Bool(true))], reopened.Properties.Custom);
    }

    [Fact]
    public void A_custom_property_is_checked_as_Excel_would_store_it()
    {
        DocumentProperties properties = new();

        Assert.Throws<ArgumentException>(() => properties.SetCustom(string.Empty, 1));
        Assert.Throws<ArgumentException>(() => properties.SetCustom(new string('n', 256), 1));
        Assert.Throws<ArgumentException>(() => properties.SetCustom("Text", new string('x', 256)));
        Assert.Throws<ArgumentException>(() => properties.SetCustom("Error", CellValue.Error("#N/A")));
        Assert.Throws<ArgumentException>(() => properties.SetCustom("Empty", CellValue.Empty));
        Assert.Throws<ArgumentException>(() => properties.SetCustom("Control", "a\u0001b"));
        Assert.Throws<ArgumentException>(() => properties.Title = "a\u0001b");
        Assert.Throws<ArgumentNullException>(() => properties.Title = null!);

        properties.SetCustom(new string('n', 255), new string('x', 255));
        properties.SetCustom("Name", "first");
        properties.SetCustom("NAME", "second");
        Assert.Equal(2, properties.Custom.Count);
        Assert.Equal(new CustomProperty("NAME", CellValue.Text("second")), properties.Custom[1]);
        Assert.False(properties.TryGetCustom("Missing", out CellValue missing));
        Assert.True(missing.IsEmpty);
    }

    [Fact]
    public async Task The_streaming_writer_and_reader_have_the_properties()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            writer.Properties.Title = "Streamed";
            writer.Properties.Keywords = "rows";
            writer.Properties.SetCustom("Rows", 10);
            await TestFiles.AddSheetAsync(writer, "A");
        });

        Assert.Empty(TestFiles.Validate(file));
        await using XlsxReader reader = await TestFiles.OpenAsync(file);
        DocumentProperties properties = await reader.GetPropertiesAsync();
        Assert.Equal("Streamed", properties.Title);
        Assert.Equal("rows", properties.Keywords);
        Assert.Equal([new CustomProperty("Rows", CellValue.Number(10))], properties.Custom);
    }
}
