using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

public sealed partial class Workbook
{
    /// <summary>
    /// The workbook's properties: title, author, company, dates and custom properties, as File, Info shows them.
    /// An opened file's own, a new workbook's empty. What is changed here is written when the workbook is saved;
    /// the rest of the file's properties stays as it was.
    /// </summary>
    public DocumentProperties Properties { get; private set; } = new();

    /// <summary>The properties as they were read, to tell what changed.</summary>
    internal DocumentProperties LoadedProperties { get; private set; } = new();

    /// <summary>The file's properties parts.</summary>
    internal PropertyParts PropertyParts { get; private set; } = PropertyParts.None;

    /// <summary>Takes the properties read from the file.</summary>
    internal void LoadProperties(DocumentProperties properties, PropertyParts parts)
    {
        Properties = properties;
        LoadedProperties = properties.Clone();
        PropertyParts = parts;
    }
}
