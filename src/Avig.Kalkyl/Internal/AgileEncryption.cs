using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// A password-protected workbook as Excel 365 saves it (File, Info, Protect Workbook, Encrypt with
/// Password): ECMA-376 Agile Encryption with AES-256 in CBC mode and SHA-512, the key from the
/// password in 100 000 rounds, the package encrypted in 4096-byte segments, and an HMAC over the
/// encrypted package. The result is a compound file with the streams EncryptionInfo and
/// EncryptedPackage and the DataSpaces storage Excel writes beside them.
/// </summary>
internal static class AgileEncryption
{
    public const int SpinCount = 100_000;

    private const int SegmentLength = 4096;
    private const string EncryptionNamespace = "http://schemas.microsoft.com/office/2006/encryption";
    private const string PasswordNamespace = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

    private static readonly byte[] VerifierInputBlock = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
    private static readonly byte[] VerifierValueBlock = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
    private static readonly byte[] KeyValueBlock = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];
    private static readonly byte[] HmacKeyBlock = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
    private static readonly byte[] HmacValueBlock = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];

    /// <summary>The DataSpaces streams Excel writes beside the encrypted package; they are the same in every file.</summary>
    private static readonly (string Path, string Hex)[] DataSpaces =
    [
        ("\u0006DataSpaces/Version", "3C0000004D006900630072006F0073006F00660074002E0043006F006E007400610069006E00650072002E004400610074006100530070006100630065007300010000000100000001000000"),
        ("\u0006DataSpaces/DataSpaceMap", "08000000010000006800000001000000000000002000000045006E0063007200790070007400650064005000610063006B00610067006500320000005300740072006F006E00670045006E006300720079007000740069006F006E004400610074006100530070006100630065000000"),
        ("\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace", "0800000001000000320000005300740072006F006E00670045006E006300720079007000740069006F006E005400720061006E00730066006F0072006D000000"),
        ("\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary", "58000000010000004C0000007B00460046003900410033004600300033002D0035003600450046002D0034003600310033002D0042004400440035002D003500410034003100430031004400300037003200340036007D004E0000004D006900630072006F0073006F00660074002E0043006F006E007400610069006E00650072002E0045006E006300720079007000740069006F006E005400720061006E00730066006F0072006D00000001000000010000000100000000000000000000000000000004000000"),
    ];

    /// <summary>Whether the bytes are a compound file, which a password-protected workbook is.</summary>
    public static bool IsCompoundFile(ReadOnlySpan<byte> start)
    {
        return start.Length >= 8 && start[..8].SequenceEqual(CompoundFile.Signature) == true;
    }

    /// <summary>The package encrypted with the password, as a compound file. The fuzzer passes a small <paramref name="spinCount"/> to stay fast.</summary>
    public static byte[] Encrypt(byte[] package, string password, int spinCount = SpinCount)
    {
        byte[] keySalt = RandomNumberGenerator.GetBytes(16);
        byte[] passwordSalt = RandomNumberGenerator.GetBytes(16);
        byte[] secretKey = RandomNumberGenerator.GetBytes(32);
        byte[] verifierInput = RandomNumberGenerator.GetBytes(16);
        byte[] hmacKey = RandomNumberGenerator.GetBytes(64);

        byte[] encryptedPackage = EncryptPackage(package, secretKey, keySalt);
        byte[] hmacValue = HMACSHA512.HashData(hmacKey, encryptedPackage);
        byte[] encryptedHmacKey = Aes(secretKey, Iv(keySalt, HmacKeyBlock), hmacKey, true);
        byte[] encryptedHmacValue = Aes(secretKey, Iv(keySalt, HmacValueBlock), hmacValue, true);

        byte[] passwordHash = PasswordHash(password, passwordSalt, spinCount);
        byte[] encryptedVerifierInput = Aes(Key(passwordHash, VerifierInputBlock), passwordSalt, verifierInput, true);
        byte[] encryptedVerifierValue = Aes(Key(passwordHash, VerifierValueBlock), passwordSalt, SHA512.HashData(verifierInput), true);
        byte[] encryptedKeyValue = Aes(Key(passwordHash, KeyValueBlock), passwordSalt, secretKey, true);

        XNamespace encryption = EncryptionNamespace;
        XNamespace keyEncryptor = PasswordNamespace;
        XElement info = new(
            encryption + "encryption",
            new XAttribute(XNamespace.Xmlns + "p", PasswordNamespace),
            new XElement(encryption + "keyData", CipherAttributes(keySalt)),
            new XElement(encryption + "dataIntegrity", new XAttribute("encryptedHmacKey", Convert.ToBase64String(encryptedHmacKey)), new XAttribute("encryptedHmacValue", Convert.ToBase64String(encryptedHmacValue))),
            new XElement(
                encryption + "keyEncryptors",
                new XElement(
                    encryption + "keyEncryptor",
                    new XAttribute("uri", PasswordNamespace),
                    new XElement(
                        keyEncryptor + "encryptedKey",
                        new XAttribute("spinCount", spinCount),
                        CipherAttributes(passwordSalt),
                        new XAttribute("encryptedVerifierHashInput", Convert.ToBase64String(encryptedVerifierInput)),
                        new XAttribute("encryptedVerifierHashValue", Convert.ToBase64String(encryptedVerifierValue)),
                        new XAttribute("encryptedKeyValue", Convert.ToBase64String(encryptedKeyValue))))));

        byte[] xml = Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + info.ToString(SaveOptions.DisableFormatting));
        byte[] encryptionInfo = new byte[8 + xml.Length];
        BinaryPrimitives.WriteUInt16LittleEndian(encryptionInfo, 4);
        BinaryPrimitives.WriteUInt16LittleEndian(encryptionInfo.AsSpan(2), 4);
        BinaryPrimitives.WriteUInt32LittleEndian(encryptionInfo.AsSpan(4), 0x40);
        xml.CopyTo(encryptionInfo, 8);

        List<(string Path, byte[] Data)> streams = [.. DataSpaces.Select(stream => (stream.Path, Convert.FromHexString(stream.Hex)))];
        streams.Add(("EncryptionInfo", encryptionInfo));
        streams.Add(("EncryptedPackage", encryptedPackage));

        return CompoundFile.Write(streams);
    }

    /// <summary>
    /// The package inside a password-protected workbook: Forbidden for a wrong password, Invalid for
    /// an encryption Avig.Kalkyl does not read (the older Standard encryption), and InvalidDataException
    /// for a damaged file.
    /// </summary>
    public static Result<byte[]> Decrypt(byte[] file, string password, long maxBytes)
    {
        Dictionary<string, byte[]> streams = CompoundFile.Read(file, maxBytes);

        if (streams.TryGetValue("EncryptionInfo", out byte[]? encryptionInfo) == false || streams.TryGetValue("EncryptedPackage", out byte[]? encryptedPackage) == false)
        {
            return Result<byte[]>.Invalid("The file is not an .xlsx workbook. It is an old .xls workbook, which cannot be read; save it as .xlsx in Excel.");
        }

        if (encryptionInfo.Length < 8 || BinaryPrimitives.ReadUInt16LittleEndian(encryptionInfo) != 4 || BinaryPrimitives.ReadUInt16LittleEndian(encryptionInfo.AsSpan(2)) != 4)
        {
            return Result<byte[]>.Invalid($"{KalkylError.PasswordPrefix}, encrypted in a way Avig.Kalkyl does not read (the Standard encryption of Excel 2007 and 2010). Open it in Excel and save it again with a password.");
        }

        XElement info;

        try
        {
            using MemoryStream stream = new(encryptionInfo, 8, encryptionInfo.Length - 8);
            using XmlReader reader = XmlParts.CreateReader(stream);
            info = XElement.Load(reader);
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the encryption description of the workbook is not valid XML ({exception.Message}).", exception);
        }

        XElement? keyData = info.Elements().FirstOrDefault(element => element.Name.LocalName == "keyData");
        XElement? encryptedKey = info.Descendants().FirstOrDefault(element => element.Name.LocalName == "encryptedKey" && element.Name.NamespaceName == PasswordNamespace);

        if (keyData is null || encryptedKey is null)
        {
            return Result<byte[]>.Invalid($"{KalkylError.PasswordPrefix} or a certificate, in a way Avig.Kalkyl does not read.");
        }

        if (IsSupported(keyData) == false || IsSupported(encryptedKey) == false)
        {
            return Result<byte[]>.Invalid($"{KalkylError.PasswordPrefix}, encrypted with another cipher than AES with SHA-1, SHA-256, SHA-384 or SHA-512, which Avig.Kalkyl does not read.");
        }

        if (int.TryParse((string?)encryptedKey.Attribute("spinCount"), out int spinCount) == false || spinCount < 0 || spinCount > 10_000_000)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the encryption's spin count is missing or not one Excel writes.");
        }

        HashAlgorithmName hash = HashOf(encryptedKey);
        int keyBytes = KeyBytes(encryptedKey);
        byte[] passwordSalt = Bytes(encryptedKey, "saltValue");
        byte[] passwordHash = PasswordHash(password, passwordSalt, spinCount, hash);
        byte[] verifierInput = Aes(Key(passwordHash, VerifierInputBlock, keyBytes, hash), Pad(passwordSalt, 16), Bytes(encryptedKey, "encryptedVerifierHashInput"), false);
        byte[] verifierValue = Aes(Key(passwordHash, VerifierValueBlock, keyBytes, hash), Pad(passwordSalt, 16), Bytes(encryptedKey, "encryptedVerifierHashValue"), false);
        byte[] expected = Hash(hash, verifierInput[..Math.Min(verifierInput.Length, passwordSalt.Length)]);

        if (verifierValue.Length < expected.Length || CryptographicOperations.FixedTimeEquals(verifierValue.AsSpan(0, expected.Length), expected) == false)
        {
            return Result<byte[]>.Forbidden($"{KalkylError.PasswordPrefix}, and the one given is not it.");
        }

        byte[] decryptedKey = Aes(Key(passwordHash, KeyValueBlock, keyBytes, hash), Pad(passwordSalt, 16), Bytes(encryptedKey, "encryptedKeyValue"), false);

        if (decryptedKey.Length < KeyBytes(keyData))
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the encrypted key of the workbook is shorter than its key size.");
        }

        byte[] secretKey = decryptedKey[..KeyBytes(keyData)];
        byte[] keySalt = Bytes(keyData, "saltValue");

        if (encryptedPackage.Length < 8)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the encrypted package of the workbook is empty.");
        }

        long size = (long)BinaryPrimitives.ReadUInt64LittleEndian(encryptedPackage);

        if (size < 0 || size > maxBytes || size > encryptedPackage.Length)
        {
            throw new InvalidDataException($"The encrypted workbook says it holds {size:N0} bytes, more than the encrypted package or the limit set in KalkylLimits.MaxUncompressedBytes.");
        }

        HashAlgorithmName dataHash = HashOf(keyData);
        byte[] package = new byte[size];
        int segment = 0;

        for (long offset = 0; offset < size; offset += SegmentLength, segment++)
        {
            long start = 8 + offset;
            int length = (int)Math.Min(SegmentLength, encryptedPackage.Length - start);
            length -= length % 16;

            if (length <= 0)
            {
                throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the encrypted package of the workbook is shorter than its size says.");
            }

            byte[] plain = Aes(secretKey, Iv(keySalt, SegmentBlock(segment), dataHash), encryptedPackage.AsSpan((int)start, length).ToArray(), false);
            int count = (int)Math.Min(plain.Length, size - offset);
            plain.AsSpan(0, count).CopyTo(package.AsSpan((int)offset));
        }

        return package;
    }

    private static object[] CipherAttributes(byte[] salt)
    {
        return
        [
            new XAttribute("saltSize", 16),
            new XAttribute("blockSize", 16),
            new XAttribute("keyBits", 256),
            new XAttribute("hashSize", 64),
            new XAttribute("cipherAlgorithm", "AES"),
            new XAttribute("cipherChaining", "ChainingModeCBC"),
            new XAttribute("hashAlgorithm", "SHA512"),
            new XAttribute("saltValue", Convert.ToBase64String(salt)),
        ];
    }

    private static bool IsSupported(XElement element)
    {
        string? cipher = (string?)element.Attribute("cipherAlgorithm");
        string? chaining = (string?)element.Attribute("cipherChaining");
        string? hash = (string?)element.Attribute("hashAlgorithm");

        return cipher == "AES" && chaining == "ChainingModeCBC" && hash is "SHA1" or "SHA256" or "SHA384" or "SHA512" && KeyBytes(element) is 16 or 24 or 32;
    }

    private static int KeyBytes(XElement element)
    {
        if (int.TryParse((string?)element.Attribute("keyBits"), out int bits) == false)
        {
            return 0;
        }

        return bits / 8;
    }

    private static HashAlgorithmName HashOf(XElement element)
    {
        return (string?)element.Attribute("hashAlgorithm") switch
        {
            "SHA1" => HashAlgorithmName.SHA1,
            "SHA256" => HashAlgorithmName.SHA256,
            "SHA384" => HashAlgorithmName.SHA384,
            _ => HashAlgorithmName.SHA512,
        };
    }

    private static byte[] Bytes(XElement element, string name)
    {
        try
        {
            return Convert.FromBase64String((string?)element.Attribute(name) ?? string.Empty);
        }
        catch (FormatException exception)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the encryption's {name} is not base64.", exception);
        }
    }

    private static byte[] Hash(HashAlgorithmName hash, byte[] data)
    {
        if (hash == HashAlgorithmName.SHA1)
        {
            // Excel 2010 encrypted with SHA-1; it is read, never written.
#pragma warning disable CA5350
            return SHA1.HashData(data);
#pragma warning restore CA5350
        }

        if (hash == HashAlgorithmName.SHA256)
        {
            return SHA256.HashData(data);
        }

        if (hash == HashAlgorithmName.SHA384)
        {
            return SHA384.HashData(data);
        }

        return SHA512.HashData(data);
    }

    /// <summary>The password's hash: of the salt and the password in UTF-16, then of the round number (little-endian) and the hash, spin-count times.</summary>
    private static byte[] PasswordHash(string password, byte[] salt, int spinCount = SpinCount, HashAlgorithmName? algorithm = null)
    {
        HashAlgorithmName hash = algorithm ?? HashAlgorithmName.SHA512;
        byte[] value = Hash(hash, [.. salt, .. Encoding.Unicode.GetBytes(password)]);
        byte[] buffer = new byte[4 + value.Length];

        for (int round = 0; round < spinCount; round++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(buffer, round);
            value.CopyTo(buffer, 4);
            value = Hash(hash, buffer);
        }

        return value;
    }

    /// <summary>A key from the password's hash and a block key, cut to the key's length or padded with 0x36.</summary>
    private static byte[] Key(byte[] passwordHash, byte[] block, int keyBytes = 32, HashAlgorithmName? algorithm = null)
    {
        byte[] derived = Hash(algorithm ?? HashAlgorithmName.SHA512, [.. passwordHash, .. block]);

        return PadWith(derived, keyBytes, 0x36);
    }

    /// <summary>An initialisation vector: the hash of the salt and a block key, cut to the AES block.</summary>
    private static byte[] Iv(byte[] salt, byte[] block, HashAlgorithmName? algorithm = null)
    {
        return PadWith(Hash(algorithm ?? HashAlgorithmName.SHA512, [.. salt, .. block]), 16, 0x36);
    }

    private static byte[] SegmentBlock(int segment)
    {
        byte[] block = new byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(block, segment);

        return block;
    }

    private static byte[] Pad(byte[] value, int length)
    {
        return PadWith(value, length, 0x36);
    }

    private static byte[] PadWith(byte[] value, int length, byte filler)
    {
        byte[] result = new byte[length];
        result.AsSpan().Fill(filler);
        value.AsSpan(0, Math.Min(length, value.Length)).CopyTo(result);

        return result;
    }

    private static byte[] Aes(byte[] key, byte[] iv, byte[] data, bool encrypt)
    {
        using Aes aes = System.Security.Cryptography.Aes.Create();
        aes.Key = key;

        if (encrypt == true)
        {
            byte[] padded = new byte[(data.Length + 15) / 16 * 16];
            data.CopyTo(padded, 0);

            return aes.EncryptCbc(padded, iv, PaddingMode.None);
        }

        if (data.Length % 16 != 0)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: an encrypted value of the workbook is not a whole number of AES blocks.");
        }

        return aes.DecryptCbc(data, iv, PaddingMode.None);
    }

    /// <summary>The encrypted package: its length in 8 bytes, then each 4096-byte segment encrypted with its own IV.</summary>
    private static byte[] EncryptPackage(byte[] package, byte[] secretKey, byte[] keySalt)
    {
        using MemoryStream output = new();
        byte[] size = new byte[8];
        BinaryPrimitives.WriteUInt64LittleEndian(size, (ulong)package.Length);
        output.Write(size);

        for (int offset = 0, segment = 0; offset < package.Length; offset += SegmentLength, segment++)
        {
            byte[] chunk = package.AsSpan(offset, Math.Min(SegmentLength, package.Length - offset)).ToArray();
            output.Write(Aes(secretKey, Iv(keySalt, SegmentBlock(segment)), chunk, true));
        }

        return output.ToArray();
    }
}
