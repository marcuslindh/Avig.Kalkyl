using System.Globalization;
using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Xml;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <summary>
/// Reads the rows of one worksheet. Each call to <see cref="ReadRowsAsync"/> starts over from
/// the top of the sheet.
/// </summary>
public sealed class SheetReader
{
    private readonly ZipArchiveEntry entry;
    private readonly IReadOnlyList<string> sharedStrings;
    private readonly IReadOnlyDictionary<int, RichText> richStrings;
    private readonly StyleTable styles;
    private readonly bool uses1904;

    internal SheetReader(SheetInfo info, ZipArchiveEntry entry, IReadOnlyList<string> sharedStrings, StyleTable styles, bool uses1904, IReadOnlyDictionary<int, RichText> richStrings)
    {
        this.richStrings = richStrings;
        Info = info;
        this.entry = entry;
        this.sharedStrings = sharedStrings;
        this.styles = styles;
        this.uses1904 = uses1904;
    }

    /// <summary>The sheet's name, position and visibility.</summary>
    public SheetInfo Info { get; }

    /// <summary>
    /// Reads the rows from the top. Only rows the file has are returned, so <see cref="Row.Index"/>
    /// can jump. A file damaged in the middle of a sheet throws <see cref="InvalidDataException"/>
    /// when the damaged row is reached.
    /// </summary>
    /// <param name="cancellationToken">Cancels the reading.</param>
    /// <returns>The rows.</returns>
    public async IAsyncEnumerable<Row> ReadRowsAsync([EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        CellContext context = new(sharedStrings, styles, uses1904, Info.Name) { RichStrings = richStrings };

        int previousRow = -1;
        bool inSheetData = false;
        bool rowsRead = false;

        while (await CellXml.ReadAsync(reader, context) == true)
        {
            // Only the rows in the worksheet's sheetData are rows, as the document model reads
            // them: a row elsewhere (in an unknown element after sheetData) is kept as it is when
            // the workbook is saved, and is not part of the sheet.
            if (reader.Depth == 1 && XmlParts.IsElement(reader, "sheetData") == true)
            {
                // A damaged file can have two; the first counts.
                inSheetData = reader.IsEmptyElement == false && rowsRead == false;
                rowsRead = true;

                continue;
            }

            if (reader.Depth == 1 && reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "sheetData")
            {
                inSheetData = false;

                continue;
            }

            if (inSheetData == false || XmlParts.IsElement(reader, "row") == false)
            {
                continue;
            }

            cancellationToken.ThrowIfCancellationRequested();
            int rowIndex = CellXml.RowIndex(reader, previousRow, context);

            previousRow = rowIndex;

            if (reader.IsEmptyElement == true)
            {
                yield return new Row(rowIndex, []);

                continue;
            }

            yield return await ReadRowAsync(reader, rowIndex, context);
        }
    }

    private static async Task<Row> ReadRowAsync(XmlReader reader, int rowIndex, CellContext context)
    {
        int depth = reader.Depth;
        List<(int Column, Cell Cell)> cells = [];
        int previousColumn = -1;
        int lastColumn = -1;
        await CellXml.ReadAsync(reader, context);

        while (XmlParts.IsEnd(reader, depth) == false)
        {
            if (XmlParts.IsElement(reader, "c") == true)
            {
                ParsedCell parsed = await CellXml.ReadCellAsync(reader, rowIndex, previousColumn, context);
                previousColumn = parsed.Column;

                if (parsed.Cell.IsEmpty == false)
                {
                    lastColumn = Math.Max(lastColumn, parsed.Column);
                }

                // An empty cell too: of a cell that is there twice the last one counts, as in the document model.
                cells.Add((parsed.Column, parsed.Cell));

                continue;
            }

            if (await CellXml.ReadAsync(reader, context) == false)
            {
                break;
            }
        }

        Cell[] dense = new Cell[lastColumn + 1];

        foreach ((int column, Cell cell) in cells)
        {
            if (column <= lastColumn)
            {
                dense[column] = cell;
            }
        }

        return new Row(rowIndex, dense);
    }
}
