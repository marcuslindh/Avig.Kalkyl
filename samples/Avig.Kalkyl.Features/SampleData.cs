namespace Avig.Kalkyl.Features;

/// <summary>The files and data the samples start from: a budget, sales figures, customers and a logo.</summary>
public static class SampleData
{
    /// <summary>The months of the budget and the sales.</summary>
    public static readonly string[] Months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

    /// <summary>A small PNG: the logo the picture samples use.</summary>
    public static byte[] Logo { get; } = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAGAAAAAwCAYAAADuFn/PAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAPKSURBVHhe7ZrJaxRBFMbzR4QQDcE9xCXk7Nm7d8/+ASHigjtKVEQdDBPcQkKGHARF8SCejAcRFIRADiIIioIgDLgGNxRKvtLXPF5VV/f09FSN6XrwQ1JT011+X9Wr19XTMzr2XkXC0SMbIn6JBgQmGhCYaEBgogGBiQYEJhoQmNINGD7yzGB0vGn0i/ylbQO2Hnil1p95oFZdnVW98+dS6Z++ptZeuKe2HHxhXKPKFDZg277XanDyliF0HgYuzUcj/lHIgHVn76veRs0QtlWwIqqenloyYGTPOzVYv2EI2Q6rLzfUyN63xr2qQm4DIH5Wni9K/8wVndLkPatAbgMGpq4bwpUJzK1iOsplgM75FtHKZs3FO8a9VzqZBqBaKWPDzYt+brCMY6WSaUDZm24WOhVZxtEpxqaXFWJh6afxmQ+cBujZbxGp0wwdXzTGwll8+UuLVoZw+D7FrvOfjc87jdMAX7lf4toLdhz9mAhGgTbZLy9dvQJwfCDF8UHf3GRqRVS/+00LxlfBofllo9//QqoBeDiSwvhk8+HnxpjAm+ZvLfrcwnd1+/GPxAzeZ3f9S2LO6Ztfk3a+emAk2ngK4tdAOuIm00pBlLlaUg1ANSJF8cmmk0+MMe2c+JSIAJEx8ylkGqLg5vD+uBbabAZAfFd4MWDoxFNDFJ/ghFWOCbOeAn/bZrSt7/b9H3QbrRisIupnM8C2MXPzvBiwceKRIYpPUADIMVFAXGqjNMFFBTwNIX3w73OzbAZQ8PsASn9eDEAKkKL4RBrABU0LSisEBYTk3+fpymUA3z94Xy8GdNseQOnDFa40xKsn3sdlgLwehRcD8KZLiuKT4WNLyViQw13/eUoNCN7OZz31kSWrzQB+PdoDsBoobGMoSqoBAPW4FMYLjZo+/qZx8BJQCghodiMgOv9MhqyWbAbwDdcW3gzAE6khjgfwypKPg4skBQR8psuNk6chm3A2AwBMoJWAf/k9bNcpitMAnMlIcXyACkyOJTSukrcdnAaATr0FS6Nvdir1GMIXqKaQ82m14W/+VCyrrXbINMD3Kthw6qExBt+4noTLnP0g0wBQ9OcnrYIX9PLeIcDM53sDAmWw3ODLIJcBqEjw4lwKViaouKr4Yj6XAQDPBR0rSxu1yr2KJHIbAPCGrOyVAFOrKj5oyQCAdIQ6XQpZBFRYVUw7nJYNIHBcXXQ1YNZ3Q7XTDRQ2QDPe1A9NeX+0hRkP4fkxQ9VpzwAGREUuxzGyBAdrVf79p4vSDIgUIxoQmGhAYKIBgYkGBCYaEJhoQGD+AMhVBS44oPVlAAAAAElFTkSuQmCC");

    /// <summary>The logo as a picture.</summary>
    public static Picture LogoPicture()
    {
        return Check(Picture.FromBytes(Logo));
    }

    /// <summary>Writes the logo to a file.</summary>
    public static Task WriteLogoAsync(string path)
    {
        return File.WriteAllBytesAsync(path, Logo);
    }

    /// <summary>
    /// The budget: the sheet Budget with Month (A), Amount (B) and Target (C) for twelve months in rows 2–13,
    /// a Note (D) on some months, and the total in row 14.
    /// </summary>
    public static Workbook Budget()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Check(book.AddSheet("Budget"));
        Style heading = new() { Bold = true, Background = "#DDEBF7" };

        sheet["A1"] = Cell.Of("Month").WithStyle(heading);
        sheet["B1"] = Cell.Of("Amount").WithStyle(heading);
        sheet["C1"] = Cell.Of("Target").WithStyle(heading);
        sheet["D1"] = Cell.Of("Note").WithStyle(heading);
        int[] amounts = [4200, 3900, 5100, 4800, 6200, 7100, 6900, 5600, 5900, 6400, 7800, 9100];

        for (int month = 0; month < 12; month++)
        {
            sheet[month + 1, 0] = Months[month];
            sheet[month + 1, 1] = Cell.Of(amounts[month]).NumberFormat("#,##0");
            sheet[month + 1, 2] = Cell.Of(5000 + (month * 250)).NumberFormat("#,##0");
        }

        sheet["D4"] = "late";
        sheet["D9"] = "late";
        sheet["D12"] = "on time";
        sheet["A14"] = Cell.Of("Total").Bold();
        sheet["B14"] = Cell.FromFormula("SUM(B2:B13)").Bold().NumberFormat("#,##0");
        sheet["C14"] = Cell.FromFormula("SUM(C2:C13)").Bold().NumberFormat("#,##0");
        sheet.SetColumnWidth(0, 12);
        sheet.SetColumnWidth(1, 12);
        sheet.SetColumnWidth(2, 12);

        return book;
    }

    /// <summary>Saves <see cref="Budget"/>, calculated.</summary>
    public static async Task BudgetAsync(string path)
    {
        Workbook book = Budget();
        await book.RecalculateAsync();
        Check(await book.SaveAsync(path));
    }

    /// <summary>
    /// Sales figures: the sheet Data with Year, Month, Region, Product, Sales and Units in A1:F49, two years
    /// of two regions and two products by month (2025 and 2026; North and South; Chairs and Desks).
    /// </summary>
    public static Workbook Sales()
    {
        Workbook book = Workbook.Create();
        Worksheet data = Check(book.AddSheet("Data"));
        string[] headings = ["Year", "Month", "Region", "Product", "Sales", "Units"];

        for (int column = 0; column < headings.Length; column++)
        {
            data[0, column] = Cell.Of(headings[column]).Bold();
        }

        int row = 1;

        foreach (int year in new[] { 2025, 2026 })
        {
            for (int month = 0; month < 12; month++)
            {
                foreach ((string region, string product) in new[] { ("North", "Chairs"), ("South", "Desks") })
                {
                    int sales = 1000 + (month * 120) + ((year - 2025) * 400) + (product.Length * 60) + ((month * 7) % 5 * 90);
                    data[row, 0] = year;
                    data[row, 1] = Months[month];
                    data[row, 2] = region;
                    data[row, 3] = product;
                    data[row, 4] = sales;
                    data[row, 5] = sales / 50;
                    row++;
                }
            }
        }

        return book;
    }

    /// <summary>Saves <see cref="Sales"/>.</summary>
    public static async Task SalesAsync(string path)
    {
        Check(await Sales().SaveAsync(path));
    }

    /// <summary>Three customers.</summary>
    public static IReadOnlyList<Customer> LoadCustomers()
    {
        return
        [
            new() { Name = "Ada Lovelace", Balance = 1234.5m, Since = new DateOnly(2024, 3, 1), Level = CustomerLevel.Gold },
            new() { Name = "Alan Turing", Balance = -20m, Level = CustomerLevel.Basic },
            new() { Name = "Grace Hopper", Balance = 310m, Since = new DateOnly(2025, 9, 15), Level = CustomerLevel.Gold },
        ];
    }

    /// <summary>The customers as they would come from a database, one at a time.</summary>
    public static async IAsyncEnumerable<Customer> LoadCustomersAsync()
    {
        foreach (Customer customer in LoadCustomers())
        {
            await Task.Yield();

            yield return customer;
        }
    }

    /// <summary>The value of a result that must succeed: a sample that fails is a bug in the sample.</summary>
    public static T Check<T>(Result<T> result)
    {
        if (result.IsFailure(out string? error, out _, out T? value) == true)
        {
            throw new InvalidOperationException(error);
        }

        return value;
    }

    /// <summary>Throws when a result that must succeed did not.</summary>
    public static void Check(Result result)
    {
        if (result.IsFailure(out string? error, out _) == true)
        {
            throw new InvalidOperationException(error);
        }
    }
}

/// <summary>A customer's level.</summary>
public enum CustomerLevel
{
    /// <summary>The usual.</summary>
    Basic,

    /// <summary>The best.</summary>
    Gold,
}

/// <summary>A customer, mapped to a row by the source generator.</summary>
[KalkylRow]
public partial class Customer
{
    /// <summary>The name, in a wide first column.</summary>
    [KalkylColumn("Name", Width = 30, Order = 0)]
    public required string Name { get; init; }

    /// <summary>What the customer owes, with two decimals.</summary>
    [KalkylColumn(NumberFormat = "#,##0.00", Width = 12)]
    public decimal Balance { get; init; }

    /// <summary>When the customer came, if known.</summary>
    [KalkylColumn(NumberFormat = "yyyy-mm-dd", Width = 12)]
    public DateOnly? Since { get; init; }

    /// <summary>The level, written by name.</summary>
    public CustomerLevel Level { get; init; }

    /// <summary>Not written.</summary>
    [KalkylIgnore]
    public string Notes { get; set; } = "";
}
