using System.Xml.Linq;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// A change to a sparkline group of an opened file, made to the sheet's extension list in turn with the
/// rows and columns inserted and deleted (see <see cref="StructureXml.MoveSheetElement"/>). The group is
/// found by its place among the sheet's groups when the change is made. Only what differs between the
/// settings read and the new ones is written, so that what the model does not read (a theme colour, a
/// date axis) stays.
/// </summary>
/// <param name="Group">The group's place among the sheet's sparklineGroup elements.</param>
internal sealed record SparklineEdit(int Group)
{
    /// <summary>The group as it was read; null with <see cref="New"/> null takes it away.</summary>
    public SparklineGroupModel? Old { get; init; }

    /// <summary>The group as it becomes, or null to take it away.</summary>
    public SparklineGroupModel? New { get; init; }

    /// <summary>Whether the sparklines (their cells or data) are replaced, not only the settings.</summary>
    public bool ItemsChanged { get; init; }

    /// <summary>Makes the change in an element of the sheet part. False when nothing of the element is left.</summary>
    public bool Apply(XElement element)
    {
        List<XElement> groups = [.. element.DescendantsAndSelf().Where(item => item.Name.LocalName == "sparklineGroup")];

        if (Group >= groups.Count)
        {
            return true;
        }

        XElement group = groups[Group];

        if (New is null || Old is null)
        {
            if (ReferenceEquals(group, element) == true)
            {
                return false;
            }

            group.Remove();

            return true;
        }

        XElement before = SparklineXml.Group(Old);
        XElement after = SparklineXml.Group(New);

        foreach (XName name in before.Attributes().Select(attribute => attribute.Name).Union(after.Attributes().Select(attribute => attribute.Name)).ToList())
        {
            string? was = (string?)before.Attribute(name);
            string? becomes = (string?)after.Attribute(name);

            if (string.Equals(was, becomes, StringComparison.Ordinal) == false)
            {
                group.SetAttributeValue(name, becomes);
            }
        }

        XNamespace space = group.Name.Namespace;
        List<XElement> children = [];

        foreach (string name in SparklineXml.ColorNames)
        {
            XElement? own = Child(group, name);
            XElement wanted = Child(after, name)!;

            if ((string?)Child(before, name)?.Attribute("rgb") != (string?)wanted.Attribute("rgb") || own is null)
            {
                children.Add(new XElement(space + name, wanted.Attributes()));
            }
            else
            {
                children.Add(own);
            }
        }

        // A date axis (xm:f) stays; the sparklines are the file's unless they changed.
        children.AddRange(group.Elements().Where(child => child.Name.LocalName == "f"));

        if (ItemsChanged == true)
        {
            XElement list = Child(after, "sparklines")!;
            children.Add(new XElement(space + "sparklines", list.Elements().Select(item => new XElement(space + "sparkline", item.Elements()))));
        }
        else if (Child(group, "sparklines") is XElement list)
        {
            children.Add(list);
        }

        children.AddRange(group.Elements().Where(child => child.Name.LocalName == "extLst"));
        group.ReplaceNodes(children);

        return true;
    }

    /// <summary>Whether a change is a sparkline edit of this sheet.</summary>
    public static bool IsFor(FormulaMover.Change change, string sheet)
    {
        return change.SparklineEdit is not null && string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true;
    }

    private static XElement? Child(XElement parent, string name)
    {
        return parent.Elements().FirstOrDefault(child => child.Name.LocalName == name);
    }
}
