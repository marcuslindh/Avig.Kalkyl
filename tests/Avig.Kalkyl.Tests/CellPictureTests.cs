namespace Avig.Kalkyl.Tests;

/// <summary>
/// Pictures placed in cells (Excel 365's Place in Cell). Excel's COM cannot place one here, so the
/// answer key is Excel itself reading a file: the parts of an IMAGE formula it wrote (metadata.xml
/// with XLRICHVALUE, rdRichValueTypes.xml, the error cell with vm) with the _localImage structure of a
/// placed picture; Excel opened such files, from both writers and an opened file, without repair,
/// saw a rich value in each cell (HasRichDataType) and saved them again with the same parts.
/// </summary>
public class CellPictureTests
{
    private static Picture Png()
    {
        Assert.True(Picture.FromBytes(DrawingTests.Png).IsSuccess(out Picture? picture));

        return picture;
    }

    [Fact]
    public async Task Pictures_in_cells_are_rich_values_as_Excel_writes_them()
    {
        Picture picture = Png();
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["B2"] = Cell.FromPicture(picture);
        sheet["B3"] = Cell.FromPicture(picture);
        sheet["D1"] = Cell.FromFormula("SEQUENCE(3)");
        await book.RecalculateAsync();

        using MemoryStream file = new();
        await book.SaveAsync(file);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<c r=\"B2\" t=\"e\" vm=\"1\"><v>#VALUE!</v></c>", xml);
        Assert.Contains("<c r=\"B3\" t=\"e\" vm=\"1\"><v>#VALUE!</v></c>", xml);
        string metadata = TestFiles.ReadPart(file, "xl/metadata.xml");
        Assert.Contains("<metadataType name=\"XLDAPR\"", metadata);
        Assert.Contains("<metadataType name=\"XLRICHVALUE\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\" />", metadata);
        Assert.Contains("<xlrd:rvb i=\"0\" />", metadata);
        Assert.Contains("<valueMetadata count=\"1\"><bk><rc t=\"2\" v=\"0\" /></bk></valueMetadata>", metadata);
        Assert.Contains("<rv s=\"0\"><v>0</v><v>5</v></rv>", TestFiles.ReadPart(file, "xl/richData/rdrichvalue.xml"));
        Assert.Contains("<s t=\"_localImage\"><k n=\"_rvRel:LocalImageIdentifier\" t=\"i\" /><k n=\"CalcOrigin\" t=\"i\" /></s>", TestFiles.ReadPart(file, "xl/richData/rdrichvaluestructure.xml"));
        Assert.Contains("Target=\"/xl/media/image1.png\"", TestFiles.ReadPart(file, "xl/richData/_rels/richValueRel.xml.rels"));
        string rels = TestFiles.ReadPart(file, "xl/_rels/workbook.xml.rels");
        Assert.Contains("relationships/richValueRel\" Target=\"richData/richValueRel.xml\"", rels);
        Assert.Contains("relationships/rdRichValueTypes\" Target=\"richData/rdRichValueTypes.xml\"", rels);
        Assert.Contains("PartName=\"/xl/richData/rdrichvalue.xml\" ContentType=\"application/vnd.ms-excel.rdrichvalue+xml\"", TestFiles.ReadPart(file, "[Content_Types].xml"));

        // The cell holds the picture in the model; formulas see #VALUE!, as in the file.
        Assert.Same(picture, sheet["B2"].Picture);
        Assert.True(sheet["B2"].TryGetError(out string? error));
        Assert.Equal("#VALUE!", error);
    }

    [Fact]
    public async Task The_writer_and_an_opened_file_take_pictures_in_cells()
    {
        await using MemoryStream written = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync(["x", Cell.FromPicture(Png())]);
        });

        Assert.Empty(TestFiles.Validate(written));
        Assert.Contains("<metadataTypes count=\"1\"><metadataType name=\"XLRICHVALUE\"", TestFiles.ReadPart(written, "xl/metadata.xml"));
        Assert.Contains("vm=\"1\"", TestFiles.ReadPart(written, "xl/worksheets/sheet1.xml"));

        Workbook plain = Workbook.Create();
        Assert.True(plain.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "text";
        using MemoryStream first = new();
        await plain.SaveAsync(first);
        first.Position = 0;
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        opened.Sheets[0]["B2"] = Cell.FromPicture(Png());
        using MemoryStream saved = new();
        await opened.SaveAsync(saved);

        Assert.Empty(TestFiles.Validate(saved));
        Assert.Contains("<c r=\"B2\" t=\"e\" vm=\"1\"><v>#VALUE!</v></c>", TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml"));
        Assert.Contains("richData/rdrichvalue.xml", TestFiles.ReadPart(saved, "xl/_rels/workbook.xml.rels"));
    }

    /// <summary>
    /// A file's own pictures in cells are read into the model, and new ones go into a file whose metadata part has only
    /// dynamic arrays and pictures: its rich data is written again. The answer key is Excel 365 via COM: a file of
    /// pictures and SEQUENCE(3) saved again by Excel, opened here, given a third picture and saved, opened without
    /// repair, and Excel's own save of it had the three pictures (A5 sharing A1's rich value) and B3 = 3.
    /// </summary>
    [Fact]
    public async Task A_files_pictures_are_read_and_more_are_added_beside_its_dynamic_arrays()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.FromPicture(Png());
        sheet["B1"] = Cell.FromFormula("SEQUENCE(3)");
        await book.RecalculateAsync();
        Workbook opened = await ReopenAsync(book);
        Assert.NotNull(opened.Sheets[0]["A1"].Picture);
        Assert.Equal(DrawingTests.Png, opened.Sheets[0]["A1"].Picture!.Data.ToArray());

        opened.Sheets[0]["A5"] = Cell.FromPicture(Png());
        opened.Sheets[0]["B1"] = Cell.FromFormula("SEQUENCE(4)");
        await opened.RecalculateAsync();
        Workbook again = await ReopenAsync(opened);

        Assert.NotNull(again.Sheets[0]["A1"].Picture);
        Assert.NotNull(again.Sheets[0]["A5"].Picture);
        Assert.Equal((CellValue)4, again.Sheets[0]["B4"].Value);
        Assert.Contains("SEQUENCE(4)", again.Sheets[0]["B1"].Formula);
    }

    [Fact]
    public async Task A_file_with_other_metadata_and_an_SVG_are_refused()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.FromFormula("SEQUENCE(2)");
        await book.RecalculateAsync();
        using MemoryStream first = new();
        await book.SaveAsync(first);

        using (System.IO.Compression.ZipArchive zip = new(first, System.IO.Compression.ZipArchiveMode.Update, true))
        {
            System.IO.Compression.ZipArchiveEntry entry = zip.GetEntry("xl/metadata.xml")!;
            string xml;

            using (StreamReader reader = new(entry.Open()))
            {
                xml = reader.ReadToEnd();
            }

            entry.Delete();
            using StreamWriter writer = new(zip.CreateEntry("xl/metadata.xml").Open());
            writer.Write(xml.Replace("</metadataTypes>", "<metadataType name=\"XLMDX\" minSupportedVersion=\"120000\"/></metadataTypes>", StringComparison.Ordinal).Replace("metadataTypes count=\"1\"", "metadataTypes count=\"2\"", StringComparison.Ordinal));
        }

        first.Position = 0;
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        opened.Sheets[0]["C1"] = Cell.FromPicture(Png());

        await Assert.ThrowsAsync<InvalidOperationException>(async () => await opened.SaveAsync(new MemoryStream()));
        Assert.True(Picture.FromSvg("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"10\" height=\"10\"/>"u8, Png()).IsSuccess(out Picture? svg));
        Assert.Throws<ArgumentException>(() => Cell.FromPicture(svg));
    }

    private static async Task<Workbook> ReopenAsync(Workbook book)
    {
        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? opened));

        return opened;
    }
}
