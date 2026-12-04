namespace Avig.Kalkyl;

/// <summary>
/// Protects a sheet, as Review, Protect Sheet does: locked cells (all cells unless their style is
/// <see cref="Style.Unlocked"/>) cannot be changed, and the user may do only what is allowed here.
/// A password is stored as Excel stores it, hashed with SHA-512 and a random salt; it keeps honest
/// people honest, not a determined one. Set it with <see cref="Worksheet.Protection"/> or
/// <see cref="SheetWriter.Protect(SheetProtection)"/>.
/// </summary>
public sealed record SheetProtection
{
    private readonly string? password;

    /// <summary>The password to unprotect the sheet, at most 255 characters; null for none.</summary>
    public string? Password
    {
        get => password;
        init
        {
            if (value is not null && (value.Length == 0 || value.Length > 255))
            {
                throw new ArgumentException("A sheet password holds 1 to 255 characters.", nameof(Password));
            }

            password = value;
        }
    }

    /// <summary>Locked cells can be selected. True unless set, as in Excel.</summary>
    public bool SelectLockedCells { get; init; } = true;

    /// <summary>Unlocked cells can be selected. True unless set, as in Excel.</summary>
    public bool SelectUnlockedCells { get; init; } = true;

    /// <summary>Cells can be formatted.</summary>
    public bool FormatCells { get; init; }

    /// <summary>Columns can be formatted (widths, hiding).</summary>
    public bool FormatColumns { get; init; }

    /// <summary>Rows can be formatted (heights, hiding).</summary>
    public bool FormatRows { get; init; }

    /// <summary>Columns can be inserted.</summary>
    public bool InsertColumns { get; init; }

    /// <summary>Rows can be inserted.</summary>
    public bool InsertRows { get; init; }

    /// <summary>Hyperlinks can be inserted.</summary>
    public bool InsertHyperlinks { get; init; }

    /// <summary>Columns can be deleted.</summary>
    public bool DeleteColumns { get; init; }

    /// <summary>Rows can be deleted.</summary>
    public bool DeleteRows { get; init; }

    /// <summary>Unlocked cells can be sorted.</summary>
    public bool Sort { get; init; }

    /// <summary>Filter buttons can be used.</summary>
    public bool AutoFilter { get; init; }

    /// <summary>Pivot tables can be used.</summary>
    public bool PivotTables { get; init; }

    /// <summary>Charts, pictures and shapes can be changed.</summary>
    public bool EditObjects { get; init; }

    /// <summary>Scenarios can be changed.</summary>
    public bool EditScenarios { get; init; }
}

/// <summary>
/// Protects the workbook, as Review, Protect Workbook does: with <see cref="LockStructure"/> sheets
/// cannot be added, deleted, renamed, moved, hidden or shown. The password is hashed as for
/// <see cref="SheetProtection"/>. Set it with <see cref="Workbook.Protection"/> or <see cref="XlsxWriter.Protection"/>.
/// </summary>
public sealed record WorkbookProtection
{
    private readonly string? password;

    /// <summary>The password to unprotect the workbook, at most 255 characters; null for none.</summary>
    public string? Password
    {
        get => password;
        init
        {
            if (value is not null && (value.Length == 0 || value.Length > 255))
            {
                throw new ArgumentException("A workbook password holds 1 to 255 characters.", nameof(Password));
            }

            password = value;
        }
    }

    /// <summary>The sheets cannot be added, deleted, renamed, moved, hidden or shown. True unless set, as in Excel.</summary>
    public bool LockStructure { get; init; } = true;

    /// <summary>The workbook's windows keep their size and place. Excel for Windows has not offered this since 2013, but still honours it in a file.</summary>
    public bool LockWindows { get; init; }
}

