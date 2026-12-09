namespace Avig.Kalkyl;

/// <summary>Split panes: the window divided into two or four parts that scroll on their own, as View, Split does.</summary>
public sealed partial class Worksheet
{
    /// <summary>The height of Excel's column headings in twips (15 points), which the split's position counts from.</summary>
    private const int HeadingHeight = 300;

    /// <summary>The width of Excel's row headings in twips (26 pixels).</summary>
    private const int HeadingWidth = 390;

    private int splitRows;
    private int splitColumns;
    private bool splitRead;

    /// <summary>The number of rows above a split of the window, 0 for none. Frozen panes are <see cref="FrozenRows"/>.</summary>
    public int SplitRows
    {
        get
        {
            ReadSplit();

            return splitRows;
        }
    }

    /// <summary>The number of columns left of a split of the window, 0 for none.</summary>
    public int SplitColumns
    {
        get
        {
            ReadSplit();

            return splitColumns;
        }
    }

    /// <summary>
    /// Splits the window after the top rows and left columns, as View, Split does, so that each part
    /// scrolls on its own; 0 and 0 takes the split away. A split and frozen panes exclude each other:
    /// splitting unfreezes, and <see cref="FreezePanes"/> takes the split away. The file keeps the split
    /// as a distance, which Excel reads with the rows' heights and the columns' widths as they are now.
    /// </summary>
    /// <param name="rows">The number of rows above the split.</param>
    /// <param name="columns">The number of columns left of the split.</param>
    public void SplitPanes(int rows, int columns = 0)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(rows, CellAddress.MaxRows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columns, CellAddress.MaxColumns);
        splitRead = true;
        splitRows = rows;
        splitColumns = columns;
        frozenRows = 0;
        frozenColumns = 0;
        ViewChanged = true;
        Workbook.MarkChanged();
    }


    /// <summary>
    /// The split as the file keeps it: its distances in twips from the window's corner and the first cell of
    /// the lower right part; 0 and 0 for none.
    /// </summary>
    internal (int X, int Y, CellAddress TopLeft) SplitPane()
    {
        ReadSplit();
        int across = 0;
        int down = 0;

        if (splitColumns > 0)
        {
            across = HeadingWidth;

            for (int column = 0; column < splitColumns; column++)
            {
                across += ColumnTwips(column);
            }
        }

        if (splitRows > 0)
        {
            down = HeadingHeight;

            for (int row = 0; row < splitRows; row++)
            {
                down += RowTwips(row);
            }
        }

        return (across, down, new CellAddress(splitRows, splitColumns));
    }

    /// <summary>Forgets the split, as freezing the panes does.</summary>
    private void ClearSplit()
    {
        splitRead = true;
        splitRows = 0;
        splitColumns = 0;
    }

    /// <summary>Turns the file's split, a distance in twips, into rows and columns once the sizes are read.</summary>
    private void ReadSplit()
    {
        if (splitRead == true)
        {
            return;
        }

        splitRead = true;

        if (Source is not SheetSource source)
        {
            return;
        }

        (double across, double down) = source.Split;

        if (down > 0)
        {
            splitRows = Count(down - HeadingHeight, RowTwips, CellAddress.MaxRows);
        }

        if (across > 0)
        {
            splitColumns = Count(across - HeadingWidth, ColumnTwips, CellAddress.MaxColumns);
        }
    }

    /// <summary>How many rows or columns fit in a distance, to the nearest edge.</summary>
    private static int Count(double distance, Func<int, int> size, int limit)
    {
        double used = 0;
        int count = 0;

        while (count < limit)
        {
            int next = size(count);

            if (used + (next / 2.0) >= distance)
            {
                break;
            }

            used += next;
            count++;
        }

        return count;
    }

    private int RowTwips(int row)
    {
        if (IsRowHidden(row) == true)
        {
            return 0;
        }

        return (int)Math.Round((GetRowHeight(row) ?? 15) * 20);
    }

    private int ColumnTwips(int column)
    {
        if (IsColumnHidden(column) == true)
        {
            return 0;
        }

        return (int)ColumnPixels(GetColumnWidth(column) ?? 9.140625) * 15;
    }
}
