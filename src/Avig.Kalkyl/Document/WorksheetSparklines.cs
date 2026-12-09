using System.Xml.Linq;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>Reading, changing and taking away the sparkline groups a sheet has, the file's own included.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// The sparkline groups of the sheet: the file's own first, as they are now (with the rows and columns
    /// inserted and deleted since), then those added with <see cref="AddSparklines(Sparklines, CellRange)"/>.
    /// A group's place in the list is the index <see cref="SetSparklines(int, Sparklines)"/> and
    /// <see cref="RemoveSparklines"/> take.
    /// </summary>
    public IReadOnlyList<SparklineGroupInfo> SparklineGroups
    {
        get
        {
            List<SparklineGroupInfo> groups = [.. FileSparklineGroups().Select(pair => pair.Info)];
            groups.AddRange(extras.Sparklines.Select(Info));

            return groups;
        }
    }

    /// <summary>
    /// Changes a sparkline group, by its place in <see cref="SparklineGroups"/>: its type, colours and other
    /// settings, and its data when <see cref="Sparklines.Data"/> differs from the one read (the sparklines then
    /// take the new data's rows or columns, in the same cells). Read the group, change it with <c>with</c>, and
    /// give it back. A group of the file keeps what is not changed, such as theme colours and a date axis.
    /// </summary>
    /// <param name="index">The group's place in <see cref="SparklineGroups"/>.</param>
    /// <param name="sparklines">The new settings.</param>
    /// <returns>Success, NotFound for no such group or data on a sheet that is not there, or Invalid for data that does not fit the cells.</returns>
    public Result SetSparklines(int index, Sparklines sparklines)
    {
        ArgumentNullException.ThrowIfNull(sparklines);
        IReadOnlyList<SparklineGroupInfo> groups = SparklineGroups;

        if (index < 0 || index >= groups.Count)
        {
            return Result.NotFound($"The sheet has no sparkline group {index}; it has {groups.Count}.");
        }

        if (string.Equals(groups[index].Sparklines.Data, sparklines.Data, StringComparison.Ordinal) == true)
        {
            List<(string Data, CellAddress Cell)> items = [.. groups[index].Cells.Select(cell => (cell.Data, cell.Cell))];

            return ChangeSparklines(index, groups, new SparklineGroupModel(sparklines, items), false);
        }

        return SetSparklines(index, sparklines, groups[index].Location);
    }

    /// <summary>
    /// Changes a sparkline group and puts it in other cells, by its place in <see cref="SparklineGroups"/>: one
    /// sparkline per cell of <paramref name="location"/>, over a row or column of <see cref="Sparklines.Data"/>,
    /// paired as <see cref="AddSparklines(Sparklines, CellRange)"/> pairs them.
    /// </summary>
    /// <param name="index">The group's place in <see cref="SparklineGroups"/>.</param>
    /// <param name="sparklines">The new settings and data.</param>
    /// <param name="location">The cells, one row or one column.</param>
    /// <returns>Success, NotFound, Invalid for data that does not fit the cells, or Conflict when another group has one of the cells.</returns>
    public Result SetSparklines(int index, Sparklines sparklines, CellRange location)
    {
        ArgumentNullException.ThrowIfNull(sparklines);
        IReadOnlyList<SparklineGroupInfo> groups = SparklineGroups;

        if (index < 0 || index >= groups.Count)
        {
            return Result.NotFound($"The sheet has no sparkline group {index}; it has {groups.Count}.");
        }

        if (SheetExtras.PairSparklines(sparklines, location, Name, name => Workbook.Sheet(name).IsSuccess(out _) == true).IsFailure(out string? error, out ResultStatus status, out List<(string Data, CellAddress Cell)>? items) == true)
        {
            return Result.Failure(error, status);
        }

        for (int other = 0; other < groups.Count; other++)
        {
            if (other != index && groups[other].Cells.FirstOrDefault(cell => location.Contains(cell.Cell) == true) is SparklineCell taken)
            {
                return Result.Conflict($"Cell {taken.Cell} (row {taken.Cell.Row}, column {taken.Cell.Column}) already has a sparkline of another group.");
            }
        }

        return ChangeSparklines(index, groups, new SparklineGroupModel(sparklines, items), true);
    }

    /// <summary>As <see cref="SetSparklines(int, Sparklines, CellRange)"/>, with the cells in A1 notation.</summary>
    /// <param name="index">The group's place in <see cref="SparklineGroups"/>.</param>
    /// <param name="sparklines">The new settings and data.</param>
    /// <param name="location">The cells, such as <c>N2:N5</c>.</param>
    /// <returns>As <see cref="SetSparklines(int, Sparklines, CellRange)"/>.</returns>
    public Result SetSparklines(int index, Sparklines sparklines, string location)
    {
        return SetSparklines(index, sparklines, SheetWriter.ParseRange(location));
    }

    /// <summary>Takes a sparkline group away, by its place in <see cref="SparklineGroups"/>, as Excel's Clear Selected Sparkline Groups.</summary>
    /// <param name="index">The group's place in <see cref="SparklineGroups"/>.</param>
    /// <returns>Success, or NotFound for no such group.</returns>
    public Result RemoveSparklines(int index)
    {
        IReadOnlyList<SparklineGroupInfo> groups = SparklineGroups;

        if (index < 0 || index >= groups.Count)
        {
            return Result.NotFound($"The sheet has no sparkline group {index}; it has {groups.Count}.");
        }

        return ChangeSparklines(index, groups, null, false);
    }

    private Result ChangeSparklines(int index, IReadOnlyList<SparklineGroupInfo> groups, SparklineGroupModel? changed, bool itemsChanged)
    {
        int fromFile = groups.Count - extras.Sparklines.Count;

        if (index >= fromFile)
        {
            extras.ReplaceSparklines(index - fromFile, changed);
            Workbook.MarkChanged();

            return Result.Success();
        }

        List<(int Place, SparklineGroupInfo Info)> files = FileSparklineGroups();
        SparklineGroupInfo old = files[index].Info;
        SparklineEdit edit = new(files[index].Place)
        {
            Old = new SparklineGroupModel(old.Sparklines, [.. old.Cells.Select(cell => (cell.Data, cell.Cell))]),
            New = changed,
            ItemsChanged = itemsChanged,
        };

        Workbook.StructureChanges.Add((this, new FormulaMover.Change(Name, true, 0, 0) { SparklineEdit = edit }));
        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>The file's groups as they are now, with each one's place among the sheet's sparklineGroup elements (a group this cannot read is skipped, but counts).</summary>
    private List<(int Place, SparklineGroupInfo Info)> FileSparklineGroups()
    {
        List<(int Place, SparklineGroupInfo Info)> groups = [];
        Theme theme = Workbook.Theme ?? Theme.Office;
        int place = 0;

        foreach (XElement element in FileElements("extLst").SelectMany(list => list.Descendants()).Where(item => item.Name.LocalName == "sparklineGroup"))
        {
            if (SparklineXml.TryRead(element, theme, out SparklineGroupInfo group) == true)
            {
                groups.Add((place, group));
            }

            place++;
        }

        return groups;
    }

    private static SparklineGroupInfo Info(SparklineGroupModel model)
    {
        return new SparklineGroupInfo(model.Definition, [.. model.Items.Select(item => new SparklineCell(item.Cell, item.Data))]);
    }
}
