namespace Avig.Kalkyl;

/// <summary>Formulas replaced by the values they last had, as Excel's Paste Values over the same cells.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// Replaces every formula of the sheet by the value it last had, keeping the cells' styles, as
    /// copying the sheet and pasting values over it in Excel. A dynamic array becomes its values in
    /// every cell it spilled into. Recalculate first if cells have changed since the values were
    /// calculated; a formula never calculated becomes an empty cell with its style.
    /// </summary>
    /// <returns>The number of formulas replaced.</returns>
    public int ConvertToValues()
    {
        return ConvertToValues(new CellRange(0, 0, CellAddress.MaxRows - 1, CellAddress.MaxColumns - 1));
    }

    /// <summary>
    /// Replaces the formulas in a range by the values they last had, keeping the cells' styles. A
    /// dynamic array whose formula is in the range becomes its values in every cell it spilled
    /// into, also outside the range, since what is left of it could not spill; the cells of an
    /// array whose formula is outside the range are left as they are.
    /// </summary>
    /// <param name="range">The cells.</param>
    /// <returns>The number of formulas replaced.</returns>
    public int ConvertToValues(CellRange range)
    {
        List<(int Row, int Column, CellEntry Entry)> found = [];
        HashSet<(int Row, int Column)> anchors = [];

        foreach ((int rowIndex, RowEntry row) in rows.Between(range.First.Row, range.Last.Row))
        {
            foreach ((int column, CellEntry cell) in row.Cells.Between(range.First.Column, range.Last.Column))
            {
                if (cell.Cell.Formula is not null)
                {
                    found.Add((rowIndex, column, cell));

                    if (spills.ContainsKey((rowIndex, column)) == true)
                    {
                        anchors.Add((rowIndex, column));
                    }
                }
            }
        }

        foreach ((int row, int column) in anchors)
        {
            (int lastRow, int lastColumn) = spills[(row, column)];
            spills.Remove((row, column));

            foreach ((int rowIndex, RowEntry entry) in rows.Between(row, lastRow))
            {
                foreach ((int columnIndex, CellEntry cell) in entry.Cells.Between(column, lastColumn).ToList())
                {
                    if (cell.SpillAnchor == (row, column))
                    {
                        entry.Cells[columnIndex] = new CellEntry(Cell.Create(cell.Cell.Value, null, cell.Cell.Style), null, cell.StyleIndex, cell.StyleFromFile);
                        Workbook.MarkChanged(this, rowIndex, columnIndex);
                    }
                }
            }
        }

        foreach ((int row, int column, CellEntry cell) in found)
        {
            arrayFormulas.Remove((row, column));

            // A formula that was never calculated had no value, and leaves an empty cell.
            if (cell.Cell.Value.IsEmpty == true && cell.Cell.Style.Equals(Style.Default) == true && cell.StyleFromFile == false)
            {
                Clear(row, column);

                continue;
            }

            GetRow(row).Cells[column] = new CellEntry(Cell.Create(cell.Cell.Value, null, cell.Cell.Style), null, cell.StyleIndex, cell.StyleFromFile);
            Workbook.MarkChanged(this, row, column);
        }

        return found.Count;
    }

    /// <summary>Whether a picture was placed in a cell here since the file was read (a cell of the file's keeps its XML).</summary>
    internal bool HasNewCellPictures => rows.Any(row => row.Value.Cells.Any(cell => cell.Value.Cell.Picture is not null && cell.Value.RawXml is null));

    /// <summary>The file's cells with pictures lose their XML, so that they are written with the vm of the rich data written again.</summary>
    internal void ForgetCellPictureXml()
    {
        foreach ((int _, RowEntry row) in rows)
        {
            foreach ((int column, CellEntry cell) in row.Cells.Where(pair => pair.Value.Cell.Picture is not null && pair.Value.RawXml is not null).ToList())
            {
                row.Cells[column] = cell with { RawXml = null };
            }
        }
    }

    /// <summary>Replaces the formulas in a range in A1 notation, such as <c>B2:D10</c>, by their values.</summary>
    /// <param name="range">The range.</param>
    /// <returns>The number of formulas replaced.</returns>
    public int ConvertToValues(string range)
    {
        return ConvertToValues(ParseRange(range));
    }
}
