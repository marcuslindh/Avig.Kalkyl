using System.Globalization;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>writers</c> — the streaming writer and the document model make the same workbook of the same data. The two share
/// much of what writes a part, but each decides for itself what goes into it and in which order.
/// </summary>
internal static class WritersTarget
{
    private const int MaxRows = 12;

    private const int MaxColumns = 7;

    private static readonly string[] Texts = ["", " a ", "Öst", "=1+1", "_x0041_", "line\nbreak", "\t", "<&>", "1", "a"];

    private static readonly string[] Formats = ["0.00", "yyyy-mm-dd", "#,##0 \"kr\"", "@", "0%"];

    private static readonly string[] Formulas = ["A1+1", "SUM(A1:B3)", "SORT(A1:A3)", "A1:A2", "Second!A1", "XLOOKUP(1,A1:A3,B1:B3)", "SEQUENCE(2)", "IF(A1>1,\"x\",\"\")", "SUM(A1:A3*2)"];

    public static FuzzTarget Create()
    {
        return new FuzzTarget("writers", "the streaming writer and the document model make the same workbook of the same data", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        byte[] recipe = new byte[random.Next(20, 400)];
        random.NextBytes(recipe);

        return recipe;
    }

    /// <summary>What a sheet has, taken from the input once, so that both get the same.</summary>
    private sealed record SheetPlan(string Name, List<(List<Cell> Cells, RowOptions Options)> Rows, List<(byte Kind, byte First, byte Second)> Things, bool Filter, int FrozenRows, int FrozenColumns, bool Protected);

    private static async Task RunAsync(byte[] input)
    {
        ByteSource source = new(input);
        List<SheetPlan> plans = [Plan(source, "First"), Plan(source, "Second")];
        byte[] streamed = await StreamAsync(plans);
        byte[] saved = await DamagedFile.SaveAsync(Build(plans));
        await PackageTarget.DumpAsync("streamed.xlsx", streamed);
        await PackageTarget.DumpAsync("saved.xlsx", saved);
        Workbook left = await DamagedFile.OpenSavedAsync(saved, KalkylLimits.Default);
        Workbook right = await DamagedFile.OpenSavedAsync(streamed, KalkylLimits.Default);
        DamagedFile.Compare("The writer's file differs from the document model's", DamagedFile.Describe(left, true, false, null), DamagedFile.Describe(right, true, false, null));
        SchemaJudge.Check(null, streamed);
        SchemaJudge.Check(null, saved);
    }

    private static SheetPlan Plan(ByteSource source, string name)
    {
        List<(List<Cell> Cells, RowOptions Options)> rows = [];
        int count = source.NextByte() % (MaxRows + 1);

        for (int row = 0; row < count; row++)
        {
            List<Cell> cells = [];
            int columns = source.NextByte() % (MaxColumns + 1);

            for (int column = 0; column < columns; column++)
            {
                cells.Add(NextCell(source));
            }

            byte look = source.NextByte();
            RowOptions options = new() { Hidden = look % 11 == 0, OutlineLevel = Math.Max(0, (look % 9) - 5) };

            if (look % 7 == 0)
            {
                options = options with { Height = 12 + (look % 40) };
            }

            rows.Add((cells, options));
        }

        List<(byte Kind, byte First, byte Second)> things = [];
        int thingCount = source.NextByte() % 10;

        for (int index = 0; index < thingCount; index++)
        {
            things.Add((source.NextByte(), source.NextByte(), source.NextByte()));
        }

        byte flags = source.NextByte();

        return new SheetPlan(name, rows, things, (flags & 3) == 1, (flags >> 2) % 3, (flags >> 4) % 3, flags > 200);
    }

    private static Cell NextCell(ByteSource source)
    {
        byte kind = source.NextByte();
        byte value = source.NextByte();
        Cell cell = (kind % 8) switch
        {
            0 => Cell.Empty,
            1 => Cell.Of(Texts[value % Texts.Length]),
            2 => Cell.Of(value / 7.0),
            3 => Cell.Of((value & 1) == 1),
            4 => Cell.Of(new DateTime(2026, 1, 1).AddHours(value * 13)),
            5 => Cell.FromFormula(Formulas[value % Formulas.Length]),
            6 => Cell.Of(CellValue.Error("#N/A")),
            _ => Cell.Of((double)value),
        };

        if (kind < 128 || cell.IsEmpty == true)
        {
            return cell;
        }

        byte look = source.NextByte();
        Style style = cell.Style with { Bold = (look & 1) == 1, Italic = (look & 2) == 2, WrapText = (look & 4) == 4 };

        if ((look & 8) == 8)
        {
            style = style with { Background = "#FFF2CC", FontColor = "#C00000" };
        }

        // A date without a date format would be a number.
        if ((look & 16) == 16 && cell.Value.Kind != CellKind.Date)
        {
            style = style with { NumberFormat = Formats[look % Formats.Length] };
        }

        return cell.WithStyle(style);
    }

    private static async Task<byte[]> StreamAsync(List<SheetPlan> plans)
    {
        using MemoryStream output = new();

        await using (XlsxWriter writer = await XlsxWriter.CreateAsync(output, true))
        {
            foreach (SheetPlan plan in plans)
            {
                if ((await writer.AddSheetAsync(plan.Name)).IsSuccess(out SheetWriter? sheet) == false)
                {
                    throw new InvariantViolationException($"The writer refuses the sheet '{plan.Name}'.");
                }

                if (plan.FrozenRows + plan.FrozenColumns > 0)
                {
                    sheet.FreezePanes(plan.FrozenRows, plan.FrozenColumns);
                }

                if (plan.Filter == true)
                {
                    sheet.EnableAutoFilter();
                }

                if (plan.Protected == true)
                {
                    sheet.Protect(new SheetProtection());
                }

                foreach ((byte kind, byte first, byte second) in plan.Things.Where(thing => thing.Kind % 9 < 2))
                {
                    AddColumnThing(sheet, kind, first, second);
                }

                foreach ((List<Cell> cells, RowOptions options) in plan.Rows)
                {
                    await sheet.WriteRowAsync(cells, options);
                }

                foreach ((byte kind, byte first, byte second) in plan.Things)
                {
                    AddThing(sheet, kind, first, second);
                }
            }

            await writer.CompleteAsync();
        }

        return output.ToArray();
    }

    private static Workbook Build(List<SheetPlan> plans)
    {
        Workbook book = Workbook.Create();

        foreach (SheetPlan plan in plans)
        {
            if (book.AddSheet(plan.Name).IsSuccess(out Worksheet? sheet) == false)
            {
                throw new InvariantViolationException($"The document model refuses the sheet '{plan.Name}'.");
            }

            if (plan.FrozenRows + plan.FrozenColumns > 0)
            {
                sheet.FreezePanes(plan.FrozenRows, plan.FrozenColumns);
            }

            sheet.AutoFilter = plan.Filter;

            if (plan.Protected == true)
            {
                sheet.Protection = new SheetProtection();
            }

            for (int row = 0; row < plan.Rows.Count; row++)
            {
                (List<Cell> cells, RowOptions options) = plan.Rows[row];

                for (int column = 0; column < cells.Count; column++)
                {
                    sheet[row, column] = cells[column];
                }

                if (options.Height is double height)
                {
                    sheet.SetRowHeight(row, height);
                }

                if (options.Hidden == true)
                {
                    sheet.SetRowHidden(row, true);
                }

                if (options.OutlineLevel > 0)
                {
                    for (int level = 0; level < options.OutlineLevel; level++)
                    {
                        sheet.GroupRows(row, row);
                    }
                }
            }

            foreach ((byte kind, byte first, byte second) in plan.Things)
            {
                AddThing(sheet, kind, first, second);
            }
        }

        return book;
    }

    /// <summary>The settings of columns, which the writer takes before the first row.</summary>
    private static void AddColumnThing(SheetWriter sheet, byte kind, byte first, byte second)
    {
        if (kind % 9 == 0)
        {
            sheet.SetColumnWidth(first % MaxColumns, 5 + (second % 40));
        }
        else
        {
            sheet.SetColumnHidden(first % MaxColumns);
        }
    }

    private static void AddThing(SheetWriter sheet, byte kind, byte first, byte second)
    {
        (CellAddress cell, CellRange range) = Place(first, second);

        switch (kind % 9)
        {
            case 2:
                _ = sheet.AddNote(cell, new Note("Note " + second.ToString(CultureInfo.InvariantCulture)));

                break;
            case 3:
                _ = sheet.MergeCells(range);

                break;
            case 4:
                sheet.AddConditionalFormat(range, Rule(second));

                break;
            case 5:
                sheet.AddDataValidation(range, DataValidation.List("Yes", "No"));

                break;
            case 6:
                _ = sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:C1"), new CellRange(cell, cell));

                break;
            case 7:
                sheet.AddHyperlink(cell, Hyperlink.ToUrl("https://example.com/" + second.ToString(CultureInfo.InvariantCulture)));

                break;
            case 8:
                sheet.AddShape(new Shape(ShapeKind.Rectangle), range);

                break;
        }
    }

    private static void AddThing(Worksheet sheet, byte kind, byte first, byte second)
    {
        (CellAddress cell, CellRange range) = Place(first, second);

        switch (kind % 9)
        {
            case 0:
                sheet.SetColumnWidth(first % MaxColumns, 5 + (second % 40));

                break;
            case 1:
                sheet.SetColumnHidden(first % MaxColumns, true);

                break;
            case 2:
                _ = sheet.AddNote(cell, new Note("Note " + second.ToString(CultureInfo.InvariantCulture)));

                break;
            case 3:
                _ = sheet.MergeCells(range);

                break;
            case 4:
                sheet.AddConditionalFormat(range, Rule(second));

                break;
            case 5:
                sheet.AddDataValidation(range, DataValidation.List("Yes", "No"));

                break;
            case 6:
                _ = sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:C1"), new CellRange(cell, cell));

                break;
            case 7:
                _ = sheet.AddHyperlink(cell, Hyperlink.ToUrl("https://example.com/" + second.ToString(CultureInfo.InvariantCulture)));

                break;
            case 8:
                _ = sheet.AddShape(new Shape(ShapeKind.Rectangle), range);

                break;
        }
    }

    private static ConditionalFormat Rule(byte value)
    {
        Style style = Style.Default with { Bold = true, Background = "#FFC7CE" };

        return (value % 4) switch
        {
            0 => ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, value, style),
            1 => ConditionalFormat.WhenFormula("A1>2", style),
            2 => ConditionalFormat.WhenTextContains("a", style),
            _ => ConditionalFormat.WhenCell(ComparisonOperator.LessThan, value, style),
        };
    }

    private static (CellAddress Cell, CellRange Range) Place(byte first, byte second)
    {
        CellAddress cell = new(first % 13, (first / 13) % 8);

        return (cell, new CellRange(cell, new CellAddress(cell.Row + (second % 4), cell.Column + ((second / 4) % 3))));
    }
}
