namespace Avig.Kalkyl.Features;

/// <summary>Pictures on a sheet.</summary>
public sealed class PicturesSample : FeatureSample
{
    public override string Folder => "20-pictures";

    public override string Title => "Pictures";

    public override string Description => """
        `Picture.FromFileAsync` or `Picture.FromBytes` reads a PNG, JPEG or GIF (and `Picture.FromSvg` an SVG); a
        file that is none of these is a failed result. `AddPicture` puts it at a cell at its own size or scaled,
        or stretches it over a block of cells. `Description` is the alternative text screen readers read.
        """;

    public override string Prepared => "The sample starts from `logo.png`, a small logo.";

    public override string ResultFile => "pictures.xlsx";

    public override string ResultSheet => "Sheet1";

    public override string ResultRange => "A1:J8";

    public override Task PrepareAsync()
    {
        return SampleData.WriteLogoAsync("logo.png");
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Picture> read = await Picture.FromFileAsync("logo.png");

        if (read.IsFailure(out string? error, out _, out Picture? logo) == true)
        {
            Console.WriteLine(error);   // missing, or not a PNG, JPEG or GIF

            return;
        }

        Console.WriteLine($"{logo.Format}, {logo.Width}x{logo.Height} pixels");
        Picture described = logo with { Description = "Company logo" };   // alternative text

        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Sheet1"));
        sheet.AddPicture(described, "A1");                         // at its own size, 96 pixels to the inch
        sheet.AddPicture(described, new CellAddress(0, 3), 0.5);   // D1, at half size
        sheet.AddPicture(described, "F1:J7");                      // stretched over F1:J7
        await book.SaveAsync("pictures.xlsx");
        #endregion
    }
}
