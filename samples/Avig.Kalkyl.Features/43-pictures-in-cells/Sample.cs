namespace Avig.Kalkyl.Features;

/// <summary>Pictures placed in cells.</summary>
public sealed class CellPicturesSample : FeatureSample
{
    public override string Folder => "43-pictures-in-cells";

    public override string Title => "Pictures in cells";

    public override string Description => """
        `Cell.FromPicture` places a picture in a cell, as Excel 365's Place in Cell does: it is sized to the cell and
        moves, sorts and filters with it, unlike a picture over the cells. The pictures a file has in cells are read
        as `Cell.Picture`.
        """;

    public override string ResultFile => "products.xlsx";

    public override string ResultSheet => "Products";

    public override string ResultRange => "A1:B3";

    public override async Task RunAsync()
    {
        #region sample
        Picture logo = SampleData.LogoPicture();
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Products"));

        sheet["A1"] = Cell.Of("Product").Bold();
        sheet["B1"] = Cell.Of("Picture").Bold();
        sheet["A2"] = "Chair";
        sheet["B2"] = Cell.FromPicture(logo);               // Place in Cell: sized to the cell, sorts with it
        sheet["A3"] = "Desk";
        sheet["B3"] = Cell.FromPicture(logo with { Description = "The desk" });
        sheet.SetRowHeight(1, 40);
        sheet.SetRowHeight(2, 40);
        sheet.SetColumnWidth(1, 14);
        await book.SaveAsync("products.xlsx");

        if ((await Workbook.OpenAsync("products.xlsx")).IsSuccess(out Workbook? again) == true)
        {
            Console.WriteLine($"B2 holds a picture of {again.Sheets[0]["B2"].Picture?.Width}x{again.Sheets[0]["B2"].Picture?.Height} pixels");
        }
        #endregion
    }
}
