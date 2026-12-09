using System.Buffers.Binary;
using System.Text;
using Avig.OpenXml.Encryption;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Password-protected workbooks (ECMA-376 Agile Encryption in an OLE compound file). The answer key
/// is Excel 365 via COM: it opened the files written here with the right password (one with å, ä and
/// ö among them), refused a wrong one, and a file Excel encrypted opened here with its password.
/// </summary>
public class EncryptionTests
{
    private static async Task<byte[]> SaveAsync(Workbook book)
    {
        using MemoryStream stream = new();
        await book.SaveAsync(stream);

        return stream.ToArray();
    }

    [Fact]
    public async Task A_workbook_saved_with_a_password_opens_only_with_it()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Secret value";
        sheet["B2"] = 42;
        book.Password = "Lösen ord åäö";

        byte[] file = await SaveAsync(book);

        Assert.True(PackageEncryption.IsCompoundFile(file));
        Result<Workbook> withoutPassword = await Workbook.OpenAsync(new MemoryStream(file));
        Result<Workbook> wrong = await Workbook.OpenAsync(new MemoryStream(file), "lösen ord åäö");
        Result<Workbook> right = await Workbook.OpenAsync(new MemoryStream(file), "Lösen ord åäö");
        Assert.Equal(KalkylErrorKind.PasswordProtected, withoutPassword.ErrorKind());
        Assert.Equal(ResultStatus.Forbidden, wrong.Status);
        Assert.Equal(KalkylErrorKind.PasswordProtected, wrong.ErrorKind());
        Assert.True(right.IsSuccess(out Workbook? opened));
        Assert.Equal((CellValue)"Secret value", opened.Sheets[0]["A1"].Value);
        Assert.Equal("Lösen ord åäö", opened.Password);

        // Saved again, it keeps the password; set to null, it does not.
        byte[] again = await SaveAsync(opened);
        opened.Password = null;
        byte[] plain = await SaveAsync(opened);
        Assert.True(PackageEncryption.IsCompoundFile(again));
        Assert.Equal((byte)'P', plain[0]);
        Assert.True((await Workbook.OpenAsync(new MemoryStream(plain), "anything")).IsSuccess(out _));
        Assert.Throws<ArgumentException>(() => book.Password = string.Empty);
    }

    [Fact]
    public async Task The_streaming_writer_encrypts_too()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            writer.Password = "hemligt";
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync(["Secret", 42]);
            Assert.Throws<InvalidOperationException>(() => writer.Password = null);
        });

        byte[] bytes = file.ToArray();
        Assert.True(PackageEncryption.IsCompoundFile(bytes));
        Assert.Equal(KalkylErrorKind.PasswordProtected, (await Workbook.OpenAsync(new MemoryStream(bytes))).ErrorKind());
        Assert.True((await Workbook.OpenAsync(new MemoryStream(bytes), "hemligt")).IsSuccess(out Workbook? opened));
        Assert.Equal((CellValue)"Secret", opened.Sheets[0]["A1"].Value);
        Assert.Equal((CellValue)42, opened.Sheets[0]["B1"].Value);

        // Without a password the package goes straight to the stream, as before.
        await using MemoryStream plain = await TestFiles.WriteAsync(async writer => await (await TestFiles.AddSheetAsync(writer, "S")).WriteRowAsync(["x"]));
        Assert.Equal((byte)'P', plain.ToArray()[0]);
    }

    [Fact]
    public async Task The_encryption_is_Excels()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out _));
        book.Password = "p";

        IReadOnlyDictionary<string, byte[]> streams = CompoundFile.Read(await SaveAsync(book), long.MaxValue);

        Assert.Equal(["\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace", "\u0006DataSpaces/DataSpaceMap", "\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary", "\u0006DataSpaces/Version", "EncryptedPackage", "EncryptionInfo"], streams.Keys.Order(StringComparer.Ordinal));
        byte[] info = streams["EncryptionInfo"];
        Assert.Equal([4, 0, 4, 0, 0x40, 0, 0, 0], info[..8]);
        string xml = Encoding.UTF8.GetString(info, 8, info.Length - 8);
        Assert.Contains("<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" saltValue=\"", xml);
        Assert.Contains("<p:encryptedKey spinCount=\"100000\" saltSize=\"16\"", xml);
        Assert.Contains("encryptedHmacKey=\"", xml);
        byte[] package = streams["EncryptedPackage"];
        Assert.True(BinaryPrimitives.ReadUInt64LittleEndian(package) > 0);
        Assert.Equal(0, (package.Length - 8) % 16);
    }

    [Fact]
    public async Task An_encryption_that_is_not_read_has_an_error_kind()
    {
        // Fuzz finding (encrypted, 2026-12-04): these messages gave ErrorKind Unknown.
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out _));
        book.Password = "p";
        byte[] file = await SaveAsync(book);
        string text = Encoding.Latin1.GetString(file);
        byte[] changed = Encoding.Latin1.GetBytes(text.Replace("cipherAlgorithm=\"AES\"", "cipherAlgorithm=\"RC4\"", StringComparison.Ordinal));

        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(changed), "p");

        Assert.Equal(ResultStatus.Invalid, opened.Status);
        Assert.Equal(KalkylErrorKind.PasswordProtected, opened.ErrorKind());
    }

    [Fact]
    public void A_large_compound_file_has_a_DIFAT_and_reads_back()
    {
        // 8 MB needs more than the 109 FAT sectors the header lists.
        byte[] large = new byte[8 * 1024 * 1024];
        new Random(7).NextBytes(large);
        byte[] small = [1, 2, 3];

        byte[] file = CompoundFile.Write([("Folder/Small", small), ("Large", large), ("Empty", [])]);
        IReadOnlyDictionary<string, byte[]> streams = CompoundFile.Read(file, long.MaxValue);

        Assert.True(BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(72)) > 0);
        Assert.Equal(large, streams["Large"]);
        Assert.Equal(small, streams["Folder/Small"]);
        Assert.Empty(streams["Empty"]);
    }

    [Fact]
    public async Task A_damaged_compound_file_is_refused_without_looping()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out _));
        book.Password = "p";
        byte[] file = await SaveAsync(book);

        // Every FAT entry points to sector 0, so every chain loops.
        uint firstFat = BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(76));
        int fatOffset = (int)((firstFat + 1) * 512);

        for (int entry = 0; entry < (int)firstFat; entry++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(fatOffset + (4 * entry)), 0);
        }

        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(file), "p");
        Result<Workbook> truncated = await Workbook.OpenAsync(new MemoryStream(file[..600]), "p");

        Assert.Equal(KalkylErrorKind.Damaged, opened.ErrorKind());
        Assert.Equal(KalkylErrorKind.Damaged, truncated.ErrorKind());
    }
}
