using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <summary>What a drawing on a sheet is.</summary>
public enum DrawingKind
{
    /// <summary>A chart.</summary>
    Chart,

    /// <summary>A picture.</summary>
    Picture,

    /// <summary>A shape or a text box.</summary>
    Shape,

    /// <summary>A group of shapes and pictures.</summary>
    Group,

    /// <summary>A slicer.</summary>
    Slicer,

    /// <summary>Anything else (a form control, an object of another program).</summary>
    Other,
}

/// <summary>A picture, chart, shape or group on a sheet: its name (Excel's Selection Pane shows it), what it is, and the cells it is drawn over.</summary>
/// <param name="Name">The name, such as <c>Chart 1</c>; empty for a chart or picture added here without one.</param>
/// <param name="Kind">What it is.</param>
/// <param name="Area">The cells from its top-left corner to its bottom-right one, or null when it is placed on the sheet regardless of the cells.</param>
/// <param name="Description">The alternative text, or null.</param>
public sealed record DrawingInfo(string Name, DrawingKind Kind, CellRange? Area, string? Description);

/// <content>The pictures, charts and shapes on the sheet: listed, moved and taken away.</content>
public sealed partial class Worksheet
{
    /// <summary>The pictures, charts, shapes and groups on the sheet: the file's, where they are now, and those added.</summary>
    public IReadOnlyList<DrawingInfo> Drawings
    {
        get
        {
            List<DrawingInfo> drawings = [];

            if (TryGetFileDrawing(out XElement? part) == true)
            {
                foreach (XElement anchor in part.Elements().Where(anchor => anchor.Name.LocalName is "twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor"))
                {
                    XElement? content = StructureXml.AnchorContent(anchor);
                    string? description = (string?)content?.Descendants().FirstOrDefault(element => element.Name.LocalName == "cNvPr")?.Attribute("descr");
                    CellRange? area = null;

                    if (TryGetArea(anchor, out CellRange cells) == true)
                    {
                        area = cells;
                    }

                    drawings.Add(new DrawingInfo(StructureXml.AnchorName(anchor), KindOf(content), area, description));
                }
            }

            foreach (DrawingItem item in extras.Drawings)
            {
                DrawingKind kind = DrawingKind.Picture;

                if (item.Chart is not null)
                {
                    kind = DrawingKind.Chart;
                }
                else if (item.Shape is not null)
                {
                    kind = DrawingKind.Shape;
                }
                else if (item.Group is not null)
                {
                    kind = DrawingKind.Group;
                }
                else if (item.Slicer is not null)
                {
                    kind = DrawingKind.Slicer;
                }

                CellRange? area = item.Anchor.Area;

                if (area is null && item.Anchor.Absolute is null)
                {
                    area = new CellRange(item.Anchor.From, item.Anchor.From);
                }

                drawings.Add(new DrawingInfo(SheetExtras.DrawingName(item), kind, area, item.Picture?.Description ?? item.Shape?.Description));
            }

            return drawings;
        }
    }

    /// <summary>Draws a picture, chart, shape or group, the file's or one added with a name, over other cells: from the range's first cell to the corner after its last.</summary>
    /// <param name="name">The name, as <see cref="Drawings"/> gives it.</param>
    /// <param name="area">The cells.</param>
    /// <returns>Success, or NotFound when the sheet has nothing with that name.</returns>
    public Result MoveDrawing(string name, CellRange area)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        int moved = extras.MoveDrawings(name, area);

        if (FileHasDrawing(name) == true)
        {
            EditFileDrawing(name, area);
            moved++;
        }

        return Removed(moved, $"The sheet '{Name}' has no picture, chart or shape named '{name}'.");
    }

    /// <summary>As <see cref="MoveDrawing(string, CellRange)"/>, with the range in A1 notation.</summary>
    /// <param name="name">The name.</param>
    /// <param name="area">The cells, such as <c>E2:J15</c>.</param>
    /// <returns>As <see cref="MoveDrawing(string, CellRange)"/>.</returns>
    public Result MoveDrawing(string name, string area)
    {
        return MoveDrawing(name, SheetWriter.ParseRange(area));
    }

    /// <summary>Takes away a picture, chart, shape or group, the file's or one added with a name.</summary>
    /// <param name="name">The name, as <see cref="Drawings"/> gives it.</param>
    /// <returns>Success, or NotFound when the sheet has nothing with that name.</returns>
    public Result RemoveDrawing(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        int removed = extras.RemoveDrawings(name);

        if (FileHasDrawing(name) == true)
        {
            EditFileDrawing(name, null);
            removed++;
        }

        return Removed(removed, $"The sheet '{Name}' has no picture, chart or shape named '{name}'.");
    }

    private bool FileHasDrawing(string name)
    {
        return TryGetFileDrawing(out XElement? part) == true && part.Elements().Any(anchor => string.Equals(StructureXml.AnchorName(anchor), name, StringComparison.OrdinalIgnoreCase) == true) == true;
    }

    private void EditFileDrawing(string name, CellRange? area)
    {
        if (Source is not null || CopiedSourcePath is not null)
        {
            Workbook.StructureChanges.Add((this, new FormulaMover.Change(Name, true, 0, 0) { DrawingEdit = (name, area) }));
        }
    }

    private static DrawingKind KindOf(XElement? content)
    {
        string uri = (string?)content?.Descendants().FirstOrDefault(element => element.Name.LocalName == "graphicData")?.Attribute("uri") ?? string.Empty;

        return content?.Name.LocalName switch
        {
            "graphicFrame" when uri.Contains("/chart", StringComparison.OrdinalIgnoreCase) == true => DrawingKind.Chart,
            "graphicFrame" when uri.Contains("slicer", StringComparison.OrdinalIgnoreCase) == true => DrawingKind.Slicer,
            "pic" => DrawingKind.Picture,
            "sp" or "cxnSp" => DrawingKind.Shape,
            "grpSp" => DrawingKind.Group,
            _ => DrawingKind.Other,
        };
    }

    /// <summary>The cells an anchor is drawn over: from its from cell to its to cell (the one before, when it ends on the corner).</summary>
    private static bool TryGetArea(XElement anchor, out CellRange area)
    {
        area = default;

        if (anchor.Name.LocalName == "absoluteAnchor" || TryGetMarker(anchor, "from", out (int Column, int Row, long ColumnOffset, long RowOffset) from) == false)
        {
            return false;
        }

        // An anchor off the sheet, in a damaged file, is over no cells.
        if (from.Row >= CellAddress.MaxRows || from.Column >= CellAddress.MaxColumns)
        {
            return false;
        }

        CellAddress first = new(from.Row, from.Column);
        area = new CellRange(first, first);

        if (TryGetMarker(anchor, "to", out (int Column, int Row, long ColumnOffset, long RowOffset) to) == false)
        {
            return true;
        }

        int lastColumn = to.Column;
        int lastRow = to.Row;

        if (to.ColumnOffset == 0)
        {
            lastColumn--;
        }

        if (to.RowOffset == 0)
        {
            lastRow--;
        }

        lastColumn = Math.Clamp(lastColumn, from.Column, CellAddress.MaxColumns - 1);
        lastRow = Math.Clamp(lastRow, from.Row, CellAddress.MaxRows - 1);

        area = new CellRange(first, new CellAddress(lastRow, lastColumn));

        return true;
    }

    private static bool TryGetMarker(XElement anchor, string name, out (int Column, int Row, long ColumnOffset, long RowOffset) marker)
    {
        marker = default;
        XElement? element = anchor.Elements().FirstOrDefault(child => child.Name.LocalName == name);

        if (element is null)
        {
            return false;
        }

        marker = (Number(element, "col"), Number(element, "row"), Offset(element, "colOff"), Offset(element, "rowOff"));

        return true;
    }

    private static int Number(XElement marker, string child)
    {
        if (int.TryParse(marker.Elements().FirstOrDefault(element => element.Name.LocalName == child)?.Value, out int value) == true)
        {
            return Math.Clamp(value, 0, CellAddress.MaxColumns + CellAddress.MaxRows);
        }

        return 0;
    }

    private static long Offset(XElement marker, string child)
    {
        if (long.TryParse(marker.Elements().FirstOrDefault(element => element.Name.LocalName == child)?.Value, out long value) == true)
        {
            return value;
        }

        return 0;
    }

    /// <summary>The opened file's drawing part of this sheet as it is now: moved by the rows and columns changed and by the drawings moved or taken away since; false when it has none.</summary>
    private bool TryGetFileDrawing([System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out XElement? drawing)
    {
        return TryGetFileDrawing(out drawing, out _);
    }

    /// <summary>As <see cref="TryGetFileDrawing(out XElement?)"/>, with the drawing part's path.</summary>
    private bool TryGetFileDrawing([System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out XElement? drawing, out string path)
    {
        drawing = null;
        path = string.Empty;

        if ((Source?.Path ?? CopiedSourcePath) is not string sheetPath || Workbook.Package is not byte[] package)
        {
            return false;
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);
        string relsPath = Ooxml.RelationshipsPath(sheetPath);

        if (XmlParts.TryFindEntry(archive, relsPath, out ZipArchiveEntry? rels) == false)
        {
            return false;
        }

        try
        {
            // By id, where the last of two with the same one counts, as when the workbook is saved.
            OrderedDictionary<string, string?> targets = new(StringComparer.Ordinal);

            using (Stream stream = rels.Open())
            using (XmlReader xml = XmlParts.CreateReader(stream))
            {
                while (xml.Read() == true)
                {
                    // Without an Id it is not a relationship: saving and RemoveActiveContent do not see it either.
                    if (XmlParts.IsElement(xml, "Relationship") == false || xml.GetAttribute("Id") is not string id || xml.GetAttribute("TargetMode") is "External" || xml.GetAttribute("Target") is not string found)
                    {
                        continue;
                    }

                    targets[id] = null;

                    if (xml.GetAttribute("Type")?.EndsWith("/drawing", StringComparison.Ordinal) == true)
                    {
                        targets[id] = found;
                    }
                }
            }

            string? target = targets.Values.FirstOrDefault(value => value is not null);

            if (target is null || XmlParts.TryFindEntry(archive, Ooxml.ResolveTarget(sheetPath, target), out ZipArchiveEntry? entry) == false)
            {
                return false;
            }

            path = entry.FullName.Replace('\\', '/');
            using Stream part = entry.Open();
            using XmlReader reader = XmlParts.CreateReader(part);
            drawing = XElement.Load(reader);
            MoveFileDrawing(drawing);

            return true;
        }
        catch (XmlException)
        {
            return false;
        }
    }
}