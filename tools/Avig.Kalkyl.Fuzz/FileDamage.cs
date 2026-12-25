using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// Damages a workbook as a recipe says: the same recipe and the same file always give the same damage.
/// Half the damages hit the zip file as files are damaged in the wild (flipped bits, a cut end, lost
/// blocks, pieces lost, repeated, moved or from another file). The other half are done to an unpacked
/// part, which is packed again with a right checksum, so that they reach the XML the package parses.
/// Most of those keep the XML well-formed, since one stray byte only ever tests that broken XML is refused.
/// </summary>
internal static class FileDamage
{
    /// <summary>One damage: its kind (1 byte), the place as a share of the file (3), a length (2) and a value (2).</summary>
    public const int StepLength = 8;

    public const int MaxSteps = 20;

    /// <summary>A part larger than this unpacked is left alone, so that no input takes long because of its size.</summary>
    private const int MaxPart = 8 * 1024 * 1024;

    private static readonly string[] EdgeValues =
    [
        "0", "-1", "1", "2", "15", "16", "255", "256", "409", "410", "16383", "16384", "16385", "32767", "32768", "65535", "65536",
        "1048575", "1048576", "1048577", "2147483647", "2147483648", "-2147483648", "4294967295", "99999999999999999999",
        "0.5", "1e308", "1e309", "-0", "2958465", "2958466", "",
    ];

    /// <summary>Does the damages of a recipe, one after the other.</summary>
    /// <param name="file">The file; it is not changed.</param>
    /// <param name="steps">The damages, <see cref="StepLength"/> bytes each; what is left over at the end is ignored.</param>
    /// <param name="pickFile">Gives the file pieces are taken from, for a number.</param>
    public static byte[] Corrupt(byte[] file, ReadOnlySpan<byte> steps, Func<uint, byte[]> pickFile)
    {
        for (int step = 0; step < MaxSteps && (step + 1) * StepLength <= steps.Length; step++)
        {
            file = Damage(file, steps.Slice(step * StepLength, StepLength).ToArray(), pickFile);
        }

        return file;
    }

    /// <summary>The unpacked entries of a zip file by name, in order; false when the file is no longer one that can be read.</summary>
    public static bool TryUnpack(byte[] file, out List<(string Name, byte[] Data)> entries)
    {
        entries = [];

        try
        {
            using ZipArchive archive = new(new MemoryStream(file), ZipArchiveMode.Read);

            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                if (entry.Length > MaxPart || entry.FullName.Length == 0)
                {
                    return false;
                }

                using MemoryStream data = new();
                using Stream stream = entry.Open();
                stream.CopyTo(data);
                entries.Add((entry.FullName, data.ToArray()));
            }

            return entries.Count > 0;
        }
        catch (Exception exception) when (exception is InvalidDataException or IOException or NotSupportedException or ArgumentException)
        {
            // An earlier damage already broke the container.
            return false;
        }
    }

    /// <summary>Packs entries into a zip file, with checksums that are right for what they hold now.</summary>
    public static byte[] Pack(IReadOnlyList<(string Name, byte[] Data)> entries)
    {
        using MemoryStream output = new();

        using (ZipArchive archive = new(output, ZipArchiveMode.Create, true))
        {
            foreach ((string name, byte[] data) in entries)
            {
                ZipArchiveEntry entry = archive.CreateEntry(name, CompressionLevel.Fastest);

                // A fixed time: the same recipe gives the same bytes.
                entry.LastWriteTime = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using Stream stream = entry.Open();
                stream.Write(data);
            }
        }

        return output.ToArray();
    }

    public static bool IsXml(string name)
    {
        return name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) == true || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) == true || name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase) == true;
    }

    private static byte[] Damage(byte[] file, byte[] step, Func<uint, byte[]> pickFile)
    {
        if (file.Length == 0)
        {
            return file;
        }

        int place = step[1] | (step[2] << 8) | (step[3] << 16);
        int length = BinaryPrimitives.ReadUInt16LittleEndian(step.AsSpan(4));
        int value = BinaryPrimitives.ReadUInt16LittleEndian(step.AsSpan(6));

        if (step[0] % 16 < 8)
        {
            return DamageBytes(file, step[0] % 8, (int)((long)file.Length * place >> 24), length, value, () => pickFile((uint)(place * 257) ^ (uint)value));
        }

        return DamageInside(file, place, length, value, pickFile);
    }

    private static byte[] DamageBytes(byte[] file, int kind, int at, int length, int value, Func<byte[]> pickOther)
    {
        // Short pieces are as common as long ones: the low bits of the length say how many of the others count.
        int piece = Math.Min(1 + ((length >> 4) >> (length % 12)), file.Length - at);

        switch (kind)
        {
            case 0:
                return Overwrite(file, at, [(byte)(file[at] ^ (1 << (value % 8)))]);
            case 1:
                byte[] noise = new byte[Math.Min(piece, 64)];
                new Random(value).NextBytes(noise);

                return Overwrite(file, at, noise);
            case 2:
                // A download that was cut off, mostly near its end: a file cut early has little left to read.
                return file[..Math.Max(at, file.Length - (1 + (length * 4)))];
            case 3:
                // A block of the disk that was lost.
                int block = 512 << (value % 4);
                int from = at / block * block;

                return Overwrite(file, from, new byte[Math.Min(block, file.Length - from)]);
            case 4:
                return [.. file.AsSpan(0, at), .. file.AsSpan(at + piece)];
            case 5:
                return [.. file.AsSpan(0, at + piece), .. file.AsSpan(at)];
            case 6:
                byte[] taken = file[at..(at + piece)];
                byte[] left = [.. file.AsSpan(0, at), .. file.AsSpan(at + piece)];
                int to = (int)((long)left.Length * value >> 16);

                return [.. left.AsSpan(0, to), .. taken, .. left.AsSpan(to)];
            default:
                byte[] other = pickOther();

                if (other.Length == 0)
                {
                    return file;
                }

                int start = (int)((long)other.Length * value >> 16);

                return Overwrite(file, at, other.AsSpan(start, Math.Min(piece, other.Length - start)));
        }
    }

    private static byte[] DamageInside(byte[] file, int place, int length, int value, Func<uint, byte[]> pickFile)
    {
        if (TryUnpack(file, out List<(string Name, byte[] Data)> entries) == false)
        {
            return file;
        }

        Random random = new((length << 16) | value);
        int chosen = (int)((long)entries.Count * place >> 24);

        // Pictures and printer settings are copied, not read: one damage in eight is enough for them.
        if (IsXml(entries[chosen].Name) == false && random.Next(8) > 0)
        {
            int xml = entries.FindIndex(entry => IsXml(entry.Name));
            chosen = Math.Max(xml, 0);
        }

        // Now and then a part is gone, or there under another part's name.
        switch (random.Next(40))
        {
            case 0:
                entries.RemoveAt(chosen);

                return Pack(entries);
            case 1:
                entries[chosen] = (entries[chosen].Name, entries[random.Next(entries.Count)].Data);

                return Pack(entries);
        }

        (string name, byte[] data) = entries[chosen];
        int damages = random.Next(1, 6);

        for (int damage = 0; damage < damages && data.Length > 0; damage++)
        {
            int at = random.Next(data.Length);

            if (IsXml(name) == false)
            {
                data = DamageBytes(data, random.Next(7), at, random.Next(65536), random.Next(65536), () => []);

                continue;
            }

            data = DamageXml(data, name, at, random, pickFile);
        }

        entries[chosen] = (name, data);

        return Pack(entries);
    }

    private static byte[] DamageXml(byte[] data, string name, int at, Random random, Func<uint, byte[]> pickFile)
    {
        switch (random.Next(16))
        {
            case 0:
                return DamageBytes(data, random.Next(7), at, random.Next(65536), random.Next(65536), () => []);
            case 1:
            case 2:
            case 3:
            case 4:
                return ReplaceNumber(data, at, EdgeValues[random.Next(EdgeValues.Length)]);
            case 5:
            case 6:
                return ReplaceValue(data, at, data, random.Next(data.Length));
            case 7:
            case 8:
                return RemoveAttribute(data, at);
            case 9:
            case 10:
                return RemoveElement(data, at, out _);
            case 11:
            case 12:
                return InsertElement(data, at, data, at);
            case 13:
                byte[] left = RemoveElement(data, at, out byte[] taken);

                if (taken.Length == 0 || left.Length == 0)
                {
                    return data;
                }

                return InsertElement(left, random.Next(left.Length), taken, 0);
            default:
                // An element of the same part of another file.
                if (TryUnpack(pickFile((uint)random.NextInt64(1L << 32)), out List<(string Name, byte[] Data)> others) == false)
                {
                    return data;
                }

                byte[] other = others.Find(entry => entry.Name == name).Data ?? [];

                if (other.Length == 0)
                {
                    return data;
                }

                return InsertElement(data, at, other, random.Next(other.Length));
        }
    }

    /// <summary>Puts an edge value in place of the first number in an attribute or in text after a place.</summary>
    private static byte[] ReplaceNumber(byte[] data, int at, string value)
    {
        for (int index = at; index < data.Length; index++)
        {
            if (char.IsAsciiDigit((char)data[index]) == false || TryFindValue(data, index, out int start, out int end) == false)
            {
                continue;
            }

            int first = index;

            while (first > start && char.IsAsciiDigit((char)data[first - 1]) == true)
            {
                first--;
            }

            int last = index;

            while (last < end && char.IsAsciiDigit((char)data[last]) == true)
            {
                last++;
            }

            return [.. data.AsSpan(0, first), .. Encoding.ASCII.GetBytes(value), .. data.AsSpan(last)];
        }

        return data;
    }

    /// <summary>Puts one attribute value or text in place of another.</summary>
    private static byte[] ReplaceValue(byte[] data, int at, byte[] source, int from)
    {
        if (TryFindAttribute(data, at, out _, out int start, out int end) == false || TryFindAttribute(source, from, out _, out int sourceStart, out int sourceEnd) == false)
        {
            return data;
        }

        return [.. data.AsSpan(0, start), .. source.AsSpan(sourceStart, sourceEnd - sourceStart), .. data.AsSpan(end)];
    }

    private static byte[] RemoveAttribute(byte[] data, int at)
    {
        if (TryFindAttribute(data, at, out int name, out _, out int end) == false)
        {
            return data;
        }

        return [.. data.AsSpan(0, name), .. data.AsSpan(end + 1)];
    }

    private static byte[] RemoveElement(byte[] data, int at, out byte[] taken)
    {
        taken = [];

        if (TryFindElement(data, at, out int start, out int end) == false)
        {
            return data;
        }

        taken = data[start..end];

        return [.. data.AsSpan(0, start), .. data.AsSpan(end)];
    }

    /// <summary>Puts the element after one place in one part before the element after a place in another.</summary>
    private static byte[] InsertElement(byte[] data, int at, byte[] source, int from)
    {
        if (TryFindElement(data, at, out int start, out _) == false || TryFindElement(source, from, out int sourceStart, out int sourceEnd) == false)
        {
            return data;
        }

        return [.. data.AsSpan(0, start), .. source.AsSpan(sourceStart, sourceEnd - sourceStart), .. data.AsSpan(start)];
    }

    /// <summary>Whether a place is inside an attribute's quotes or in text, and where that begins and ends.</summary>
    private static bool TryFindValue(byte[] data, int at, out int start, out int end)
    {
        start = at;

        while (start > 0 && data[start - 1] != '"' && data[start - 1] != '>' && data[start - 1] != '<')
        {
            start--;
        }

        end = at;

        while (end < data.Length && data[end] != '"' && data[end] != '>' && data[end] != '<')
        {
            end++;
        }

        if (start == 0 || end == data.Length)
        {
            return false;
        }

        if (data[start - 1] == '>' && data[end] == '<')
        {
            return true;
        }

        // A quote before and after is also what is between two attributes; there an = comes before the first quote.
        return data[start - 1] == '"' && data[end] == '"' && start > 1 && data[start - 2] == '=';
    }

    /// <summary>The first attribute after a place: where its name (with the space before it) and its value begin, and its closing quote.</summary>
    private static bool TryFindAttribute(byte[] data, int at, out int name, out int start, out int end)
    {
        name = 0;
        end = 0;
        int equals = data.AsSpan(at).IndexOf("=\""u8);
        start = at + equals + 2;

        if (equals < 0)
        {
            return false;
        }

        int length = data.AsSpan(start).IndexOf((byte)'"');
        name = data.AsSpan(0, start).LastIndexOf((byte)' ');
        end = start + length;

        return length >= 0 && name >= 0;
    }

    /// <summary>The first element that begins after a place, but not the root, with everything in it.</summary>
    private static bool TryFindElement(byte[] data, int at, out int start, out int end)
    {
        start = at;
        end = 0;
        int depth = 0;
        bool inside = false;

        for (int index = at; index < data.Length; index++)
        {
            if (data[index] != '<' || index + 1 >= data.Length || data[index + 1] == '?' || data[index + 1] == '!')
            {
                continue;
            }

            int close = data.AsSpan(index).IndexOf((byte)'>');

            if (close < 0)
            {
                return false;
            }

            close += index;
            bool closing = data[index + 1] == '/';
            bool empty = data[close - 1] == '/';

            if (inside == false)
            {
                if (closing == true)
                {
                    continue;
                }

                inside = true;
                start = index;
            }

            if (closing == true)
            {
                depth--;
            }
            else if (empty == false)
            {
                depth++;
            }

            if (depth == 0)
            {
                end = close + 1;

                // A closing tag must come after it; otherwise it was the root.
                return data.AsSpan(end).IndexOf("</"u8) >= 0;
            }

            index = close;
        }

        return false;
    }

    /// <summary>Writes over the file from a place, as far as the file goes.</summary>
    private static byte[] Overwrite(byte[] file, int at, ReadOnlySpan<byte> bytes)
    {
        byte[] damaged = [.. file];
        bytes[..Math.Min(bytes.Length, file.Length - at)].CopyTo(damaged.AsSpan(at));

        return damaged;
    }
}
