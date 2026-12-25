using System.Xml;

namespace Avig.Kalkyl.Internal;

/// <summary>The root element of a part that is copied with changes.</summary>
internal static class RootXml
{
    /// <summary>
    /// Writes the start of the root the reader is at, with its attributes. The namespace becomes the default one also where
    /// the file has a prefix for it, as in <c>&lt;x:worksheet&gt;</c>, which Microsoft's Open XML SDK writes: what the package
    /// writes into the part has no prefix, and would otherwise belong to no namespace, which Excel refuses. What is
    /// copied keeps its prefix, which is still declared.
    /// </summary>
    public static async Task WriteStartAsync(XmlWriter xml, XmlReader reader)
    {
        if (reader.Prefix.Length == 0)
        {
            await xml.WriteStartElementAsync(string.Empty, reader.LocalName, reader.NamespaceURI);
            await xml.WriteAttributesAsync(reader, true);

            return;
        }

        await xml.WriteStartElementAsync(string.Empty, reader.LocalName, reader.NamespaceURI);

        if (reader.MoveToFirstAttribute() == false)
        {
            return;
        }

        do
        {
            // Another default namespace, if the file has one: the elements in it are declared where they are.
            if (reader.Prefix.Length == 0 && reader.LocalName == "xmlns")
            {
                continue;
            }

            string? prefix = null;
            string? space = null;

            if (reader.Prefix.Length > 0)
            {
                prefix = reader.Prefix;
                space = reader.NamespaceURI;
            }

            await xml.WriteAttributeStringAsync(prefix, reader.LocalName, space, reader.Value);
        }
        while (reader.MoveToNextAttribute() == true);

        reader.MoveToElement();
    }
}
