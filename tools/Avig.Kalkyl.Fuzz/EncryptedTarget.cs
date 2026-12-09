using System.Text;
using Avig.OpenXml.Encryption;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>encrypted</c> — a damaged password-protected workbook must give a Result failure, never an
/// exception. The template workbook is encrypted with a known password, and the compound file is
/// mutated where its structure is: the header (sector sizes, the FAT, the directory, the mini FAT
/// and the DIFAT), FAT entries, directory entries (start sector, size, siblings, child), the
/// encryption description's numbers and base64, and the encrypted package's length.
/// </summary>
internal static class EncryptedTarget
{
    private const string Password = "fuzz";

    // Ten rounds instead of 100 000: the structure is what is fuzzed, and the rounds would take most of the time.
    private static readonly byte[] Template = PackageEncryption.Encrypt(PackageTarget.Template(), Password, 10);

    private static readonly int[] HeaderFields = [26, 30, 32, 44, 48, 56, 60, 64, 68, 72, 76, 80, 84];

    private static readonly int[] DirectoryFields = [64, 66, 68, 72, 76, 116, 120, 124];

    private static readonly uint[] EdgeValues = [0, 1, 2, 3, 6, 9, 12, 0x7F, 0xFF, 0xFFFF, 0xFFFF_FFFC, 0xFFFF_FFFD, 0xFFFF_FFFE, 0xFFFF_FFFF, 0x7FFF_FFFF, 0x8000_0000, 4096, 4095];

    public static FuzzTarget Create()
    {
        return new FuzzTarget("encrypted", "a password-protected workbook mutated where the compound file and the encryption are", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        byte[] bytes = [.. Template];
        int mutations = random.Next(1, 4);

        for (int mutation = 0; mutation < mutations; mutation++)
        {
            int kind = random.Next(10);

            if (kind < 3)
            {
                Write(bytes, HeaderFields[random.Next(HeaderFields.Length)], random);
            }
            else if (kind < 5)
            {
                // A directory entry: the directory starts at the sector the header names.
                int sector = (int)BitConverter.ToUInt32(Template, 48);
                int entry = ((sector + 1) * 512) + (128 * random.Next(8));
                Write(bytes, entry + DirectoryFields[random.Next(DirectoryFields.Length)], random);
            }
            else if (kind == 5)
            {
                // A FAT entry.
                int sector = (int)BitConverter.ToUInt32(Template, 76);
                Write(bytes, ((sector + 1) * 512) + (4 * random.Next(128)), random);
            }
            else if (kind == 6)
            {
                bytes = MutateDescription(bytes, random);
            }
            else if (kind == 7)
            {
                Array.Resize(ref bytes, random.Next(1, bytes.Length));
            }
            else
            {
                bytes[random.Next(bytes.Length)] = (byte)random.Next(256);
            }
        }

        return bytes;
    }

    /// <summary>Changes a number or a base64 value in the encryption description, which is stored as text.</summary>
    private static byte[] MutateDescription(byte[] bytes, Random random)
    {
        string text = Encoding.Latin1.GetString(bytes);
        string[] attributes = ["spinCount=\"", "keyBits=\"", "hashSize=\"", "saltSize=\"", "blockSize=\"", "saltValue=\"", "encryptedKeyValue=\"", "encryptedVerifierHashInput=\"", "hashAlgorithm=\"", "cipherAlgorithm=\""];
        string attribute = attributes[random.Next(attributes.Length)];
        int at = text.IndexOf(attribute, StringComparison.Ordinal);

        if (at < 0)
        {
            return bytes;
        }

        int start = at + attribute.Length;
        int end = text.IndexOf('"', start);

        // A file cut short by an earlier mutation may have lost the closing quote.
        if (end < 0)
        {
            return bytes;
        }

        string[] values = ["0", "1", "-1", "99999", "8", "SHA1", "MD5", "AES", "RC4", "AAAA", "A", "====", "24", "128"];
        string value = values[random.Next(values.Length)];

        // The stream keeps its length: the value is cut or padded with spaces where it can be.
        string replaced = value.PadRight(end - start)[..(end - start)];

        return Encoding.Latin1.GetBytes(text[..start] + replaced + text[end..]);
    }

    private static void Write(byte[] bytes, int offset, Random random)
    {
        uint value = EdgeValues[random.Next(EdgeValues.Length)];
        int width = 4;

        if (random.Next(3) == 0)
        {
            width = 2;
        }

        for (int index = 0; index < width && offset + index < bytes.Length; index++)
        {
            bytes[offset + index] = (byte)(value >> (8 * index));
        }
    }

    private static async Task RunAsync(byte[] input)
    {
        await using MemoryStream file = new(input);
        Result<Workbook> opened = await Workbook.OpenAsync(file, Password);

        if (opened.IsSuccess(out Workbook? book) == true && book.Sheets.Count == 0)
        {
            throw new InvariantViolationException("A decrypted workbook opened without sheets.");
        }

        if (opened.IsFailure(out string? error, out _) == true && opened.ErrorKind() == KalkylErrorKind.Unknown)
        {
            throw new InvariantViolationException($"A refused encrypted file has no error kind: {error}");
        }
    }
}
