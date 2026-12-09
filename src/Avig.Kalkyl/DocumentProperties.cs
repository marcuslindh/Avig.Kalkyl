using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>
/// The workbook's properties, as File, Info and its Properties dialog show them: the title, the author and the
/// other summary fields, the company and manager, the dates, and the custom properties. An opened file's own; a
/// new workbook has none. Only what changed is written back, so what the file has beyond these stays.
/// </summary>
/// <remarks>
/// Excel sets <see cref="LastModifiedBy"/>, <see cref="Created"/> and <see cref="Modified"/> when it saves; this
/// package writes them only as they are set here.
/// </remarks>
public sealed class DocumentProperties
{
    /// <summary>The longest name and the longest text of a custom property: Excel cuts what is longer.</summary>
    public const int MaxCustomLength = 255;

    private readonly List<CustomProperty> custom = [];
    private string title = string.Empty;
    private string subject = string.Empty;
    private string author = string.Empty;
    private string keywords = string.Empty;
    private string description = string.Empty;
    private string category = string.Empty;
    private string status = string.Empty;
    private string lastModifiedBy = string.Empty;
    private string company = string.Empty;
    private string manager = string.Empty;
    private string hyperlinkBase = string.Empty;

    /// <summary>The title, or empty.</summary>
    public string Title
    {
        get => title;
        set => title = Check(value, nameof(Title));
    }

    /// <summary>The subject, or empty.</summary>
    public string Subject
    {
        get => subject;
        set => subject = Check(value, nameof(Subject));
    }

    /// <summary>The author (Excel's Author, the file's creator), or empty.</summary>
    public string Author
    {
        get => author;
        set => author = Check(value, nameof(Author));
    }

    /// <summary>The keywords (Excel's Tags), as one text, or empty.</summary>
    public string Keywords
    {
        get => keywords;
        set => keywords = Check(value, nameof(Keywords));
    }

    /// <summary>The comments (Excel's Comments, the file's description), or empty.</summary>
    public string Description
    {
        get => description;
        set => description = Check(value, nameof(Description));
    }

    /// <summary>The category, or empty.</summary>
    public string Category
    {
        get => category;
        set => category = Check(value, nameof(Category));
    }

    /// <summary>The status (Excel's Status, the file's content status), such as Draft, or empty.</summary>
    public string Status
    {
        get => status;
        set => status = Check(value, nameof(Status));
    }

    /// <summary>Who saved the file last, or empty.</summary>
    public string LastModifiedBy
    {
        get => lastModifiedBy;
        set => lastModifiedBy = Check(value, nameof(LastModifiedBy));
    }

    /// <summary>The company, or empty.</summary>
    public string Company
    {
        get => company;
        set => company = Check(value, nameof(Company));
    }

    /// <summary>The manager, or empty.</summary>
    public string Manager
    {
        get => manager;
        set => manager = Check(value, nameof(Manager));
    }

    /// <summary>The address relative hyperlinks start from (Excel's Hyperlink base), or empty.</summary>
    public string HyperlinkBase
    {
        get => hyperlinkBase;
        set => hyperlinkBase = Check(value, nameof(HyperlinkBase));
    }

    /// <summary>When the file was made, or null. Stored in UTC, as Excel stores it.</summary>
    public DateTimeOffset? Created { get; set; }

    /// <summary>When the file was saved last, or null. Stored in UTC, as Excel stores it.</summary>
    public DateTimeOffset? Modified { get; set; }

    /// <summary>
    /// The custom properties (Properties, Custom), in the file's order. A property of a kind Excel cannot make,
    /// such as a list, is not here but stays in the file.
    /// </summary>
    public IReadOnlyList<CustomProperty> Custom => custom;

    /// <summary>
    /// Sets a custom property, or adds it at the end. A name that differs only in case is the same property, as
    /// in Excel.
    /// </summary>
    /// <param name="name">The name: 1 to <see cref="MaxCustomLength"/> characters.</param>
    /// <param name="value">
    /// Text of at most <see cref="MaxCustomLength"/> characters, a number, TRUE or FALSE, or a date. A date is the
    /// local time of the machine, as Excel takes it: the file holds it in UTC, and Excel shows it in its own time zone.
    /// </param>
    /// <exception cref="ArgumentException">The name or the value is one Excel cannot store.</exception>
    public void SetCustom(string name, CellValue value)
    {
        ArgumentNullException.ThrowIfNull(name);

        if (name.Length == 0 || name.Length > MaxCustomLength)
        {
            throw new ArgumentException($"A custom property's name has 1 to {MaxCustomLength} characters.", nameof(name));
        }

        DrawingValues.XmlText(name, nameof(name));

        if (value.Kind is CellKind.Empty or CellKind.Error)
        {
            throw new ArgumentException("A custom property is text, a number, TRUE or FALSE, or a date. Remove it with RemoveCustom.", nameof(value));
        }

        if (value.TryGetText(out string? text) == true)
        {
            if (text.Length > MaxCustomLength)
            {
                throw new ArgumentException($"A custom property's text has at most {MaxCustomLength} characters.", nameof(value));
            }

            DrawingValues.XmlText(text, nameof(value));
        }

        Put(name, value);
    }

    /// <summary>Removes a custom property.</summary>
    /// <param name="name">The name, in any case.</param>
    /// <returns>False when there is no such property.</returns>
    public bool RemoveCustom(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        int index = IndexOf(name);

        if (index < 0)
        {
            return false;
        }

        custom.RemoveAt(index);

        return true;
    }

    /// <summary>Gets a custom property's value.</summary>
    /// <param name="name">The name, in any case.</param>
    /// <param name="value">The value, or empty when there is no such property.</param>
    /// <returns>False when there is no such property.</returns>
    public bool TryGetCustom(string name, out CellValue value)
    {
        ArgumentNullException.ThrowIfNull(name);
        int index = IndexOf(name);
        value = CellValue.Empty;

        if (index < 0)
        {
            return false;
        }

        value = custom[index].Value;

        return true;
    }

    /// <summary>Adds a property read from a file, whose limits are not Excel's dialog's. A second one of a name is left out.</summary>
    internal void AddRead(string name, CellValue value)
    {
        if (IndexOf(name) < 0)
        {
            custom.Add(new CustomProperty(name, value));
        }
    }

    /// <summary>A copy, to tell later what changed.</summary>
    internal DocumentProperties Clone()
    {
        DocumentProperties copy = new()
        {
            title = title,
            subject = subject,
            author = author,
            keywords = keywords,
            description = description,
            category = category,
            status = status,
            lastModifiedBy = lastModifiedBy,
            company = company,
            manager = manager,
            hyperlinkBase = hyperlinkBase,
            Created = Created,
            Modified = Modified,
        };

        copy.custom.AddRange(custom);

        return copy;
    }

    /// <summary>The fields of the core properties part, in the order Excel writes them.</summary>
    internal IReadOnlyList<(string Name, string Value)> CoreTexts()
    {
        return
        [
            ("title", title), ("subject", subject), ("creator", author), ("keywords", keywords), ("description", description),
            ("lastModifiedBy", lastModifiedBy), ("category", category), ("contentStatus", status),
        ];
    }

    /// <summary>The fields of the extended properties part, in the order Excel writes them.</summary>
    internal IReadOnlyList<(string Name, string Value)> AppTexts()
    {
        return [("Manager", manager), ("Company", company), ("HyperlinkBase", hyperlinkBase)];
    }

    /// <summary>Sets a field of the core properties part by its element's name, when it is read.</summary>
    internal void SetCoreText(string name, string value)
    {
        switch (name)
        {
            case "title":
                title = value;
                break;
            case "subject":
                subject = value;
                break;
            case "creator":
                author = value;
                break;
            case "keywords":
                keywords = value;
                break;
            case "description":
                description = value;
                break;
            case "lastModifiedBy":
                lastModifiedBy = value;
                break;
            case "category":
                category = value;
                break;
            case "contentStatus":
                status = value;
                break;
        }
    }

    /// <summary>Sets a field of the extended properties part by its element's name, when it is read.</summary>
    internal void SetAppText(string name, string value)
    {
        switch (name)
        {
            case "Manager":
                manager = value;
                break;
            case "Company":
                company = value;
                break;
            case "HyperlinkBase":
                hyperlinkBase = value;
                break;
        }
    }

    private int IndexOf(string name)
    {
        return custom.FindIndex(property => string.Equals(property.Name, name, StringComparison.OrdinalIgnoreCase) == true);
    }

    private void Put(string name, CellValue value)
    {
        int index = IndexOf(name);

        if (index < 0)
        {
            custom.Add(new CustomProperty(name, value));

            return;
        }

        custom[index] = new CustomProperty(name, value);
    }

    private static string Check(string value, string parameter)
    {
        ArgumentNullException.ThrowIfNull(value, parameter);

        return DrawingValues.XmlText(value, parameter);
    }
}

/// <summary>A custom property of the workbook.</summary>
/// <param name="Name">The name.</param>
/// <param name="Value">Text, a number, TRUE or FALSE, or a date (local time).</param>
public sealed record CustomProperty(string Name, CellValue Value);
