using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// Writes sheetProtection as Excel 365 writes it. The attributes say what is protected: formatCells
/// and the others are on unless written "0", while selectLockedCells and selectUnlockedCells are off
/// unless written "1". A password becomes Excel's hash: SHA-512 over the salt and the password in
/// UTF-16, then again over the hash and the round number 100 000 times (ECMA-376 Part 1, 18.2.29).
/// </summary>
internal static class ProtectionXml
{
    public const int SpinCount = 100_000;

    public static async Task WriteAsync(XmlWriter xml, SheetProtection protection, byte[]? salt = null)
    {
        await xml.WriteStartElementAsync(null, "sheetProtection", null);

        if (protection.Password is string password)
        {
            salt ??= RandomNumberGenerator.GetBytes(16);
            await xml.WriteAttributeStringAsync(null, "algorithmName", null, "SHA-512");
            await xml.WriteAttributeStringAsync(null, "hashValue", null, Convert.ToBase64String(Hash(password, salt, SpinCount)));
            await xml.WriteAttributeStringAsync(null, "saltValue", null, Convert.ToBase64String(salt));
            await xml.WriteAttributeStringAsync(null, "spinCount", null, SheetXml.Text(SpinCount));
        }

        await xml.WriteAttributeStringAsync(null, "sheet", null, "1");
        await OnUnlessAllowedAsync(xml, "objects", protection.EditObjects, true);
        await OnUnlessAllowedAsync(xml, "scenarios", protection.EditScenarios, true);
        await OnUnlessAllowedAsync(xml, "formatCells", protection.FormatCells, false);
        await OnUnlessAllowedAsync(xml, "formatColumns", protection.FormatColumns, false);
        await OnUnlessAllowedAsync(xml, "formatRows", protection.FormatRows, false);
        await OnUnlessAllowedAsync(xml, "insertColumns", protection.InsertColumns, false);
        await OnUnlessAllowedAsync(xml, "insertRows", protection.InsertRows, false);
        await OnUnlessAllowedAsync(xml, "insertHyperlinks", protection.InsertHyperlinks, false);
        await OnUnlessAllowedAsync(xml, "deleteColumns", protection.DeleteColumns, false);
        await OnUnlessAllowedAsync(xml, "deleteRows", protection.DeleteRows, false);

        if (protection.SelectLockedCells == false)
        {
            await xml.WriteAttributeStringAsync(null, "selectLockedCells", null, "1");
        }

        await OnUnlessAllowedAsync(xml, "sort", protection.Sort, false);
        await OnUnlessAllowedAsync(xml, "autoFilter", protection.AutoFilter, false);
        await OnUnlessAllowedAsync(xml, "pivotTables", protection.PivotTables, false);

        if (protection.SelectUnlockedCells == false)
        {
            await xml.WriteAttributeStringAsync(null, "selectUnlockedCells", null, "1");
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>Writes workbookProtection: the same hash as a sheet's, in attributes named workbookAlgorithmName and so on.</summary>
    public static async Task WriteWorkbookAsync(XmlWriter xml, WorkbookProtection protection, byte[]? salt = null)
    {
        await xml.WriteStartElementAsync(null, "workbookProtection", null);

        if (protection.Password is string password)
        {
            salt ??= RandomNumberGenerator.GetBytes(16);
            await xml.WriteAttributeStringAsync(null, "workbookAlgorithmName", null, "SHA-512");
            await xml.WriteAttributeStringAsync(null, "workbookHashValue", null, Convert.ToBase64String(Hash(password, salt, SpinCount)));
            await xml.WriteAttributeStringAsync(null, "workbookSaltValue", null, Convert.ToBase64String(salt));
            await xml.WriteAttributeStringAsync(null, "workbookSpinCount", null, SheetXml.Text(SpinCount));
        }

        if (protection.LockStructure == true)
        {
            await xml.WriteAttributeStringAsync(null, "lockStructure", null, "1");
        }

        if (protection.LockWindows == true)
        {
            await xml.WriteAttributeStringAsync(null, "lockWindows", null, "1");
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>Excel's password hash: SHA-512 of salt and password, then of the hash and each round number in little-endian.</summary>
    public static byte[] Hash(string password, byte[] salt, int spinCount)
    {
        byte[] hash = SHA512.HashData([.. salt, .. Encoding.Unicode.GetBytes(password)]);
        byte[] buffer = new byte[hash.Length + 4];

        for (int round = 0; round < spinCount; round++)
        {
            hash.CopyTo(buffer, 0);
            BinaryPrimitives.WriteInt32LittleEndian(buffer.AsSpan(hash.Length), round);
            hash = SHA512.HashData(buffer);
        }

        return hash;
    }

    /// <summary>
    /// An attribute that protects something: objects and scenarios are written "1" when protected
    /// (they default to off); the rest default to on and are written "0" when allowed.
    /// </summary>
    private static async Task OnUnlessAllowedAsync(XmlWriter xml, string name, bool allowed, bool writeWhenProtected)
    {
        if (writeWhenProtected == true && allowed == false)
        {
            await xml.WriteAttributeStringAsync(null, name, null, "1");
        }
        else if (writeWhenProtected == false && allowed == true)
        {
            await xml.WriteAttributeStringAsync(null, name, null, "0");
        }
    }
}