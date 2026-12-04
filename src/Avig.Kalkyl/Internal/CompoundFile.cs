using System.Buffers.Binary;
using System.Text;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The OLE compound file (MS-CFB) a password-protected workbook is stored in: a little file system
/// of storages and streams in sectors. Reads version 3 and 4 files, with the FAT, the DIFAT for
/// large files and the mini stream for small streams, and refuses chains that loop, point outside
/// the file or are longer than the file. Writes version 3 (512-byte sectors), as Excel does.
/// </summary>
internal static class CompoundFile
{
    public static readonly byte[] Signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    private const uint FreeSector = 0xFFFFFFFF;
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FatSector = 0xFFFFFFFD;
    private const uint DifatSector = 0xFFFFFFFC;
    private const uint NoStream = 0xFFFFFFFF;
    private const int MiniSectorSize = 64;
    private const int MiniStreamCutoff = 4096;
    private const int SectorSize = 512;
    private const int EntriesPerSector = SectorSize / 4;

    /// <summary>The streams of a compound file by path ("EncryptionInfo", "\u0006DataSpaces/Version"); InvalidDataException when it is damaged.</summary>
    public static Dictionary<string, byte[]> Read(byte[] file, long maxStreamBytes)
    {
        if (file.Length < 512 || file.AsSpan(0, 8).SequenceEqual(Signature) == false)
        {
            throw Damaged("it does not start like a compound file");
        }

        int shift = BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(30));

        if (shift is not (9 or 12) || BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(32)) != 6)
        {
            throw Damaged("its sector size is not one a compound file has");
        }

        int sectorSize = 1 << shift;
        long sectorCount = Math.Max(0, (file.Length - sectorSize) / sectorSize);
        int fatCount = (int)Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(44)), (uint)sectorCount);
        uint firstDirectory = BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(48));
        uint firstMiniFat = BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(60));
        uint firstDifat = BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(68));
        int difatCount = (int)Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(72)), (uint)sectorCount);

        // The FAT's own sectors: 109 in the header, the rest in the DIFAT chain.
        List<uint> fatSectors = [];

        for (int index = 0; index < 109 && fatSectors.Count < fatCount; index++)
        {
            fatSectors.Add(BinaryPrimitives.ReadUInt32LittleEndian(file.AsSpan(76 + (4 * index))));
        }

        uint difat = firstDifat;
        int perSector = sectorSize / 4;

        for (int visited = 0; difat < sectorCount && visited < difatCount && fatSectors.Count < fatCount; visited++)
        {
            ReadOnlySpan<byte> sector = Sector(file, difat, sectorSize, sectorCount);

            for (int index = 0; index < perSector - 1 && fatSectors.Count < fatCount; index++)
            {
                fatSectors.Add(BinaryPrimitives.ReadUInt32LittleEndian(sector[(4 * index)..]));
            }

            difat = BinaryPrimitives.ReadUInt32LittleEndian(sector[(4 * (perSector - 1))..]);
        }

        uint[] fat = new uint[fatSectors.Count * perSector];

        for (int index = 0; index < fatSectors.Count; index++)
        {
            ReadOnlySpan<byte> sector = Sector(file, fatSectors[index], sectorSize, sectorCount);

            for (int entry = 0; entry < perSector; entry++)
            {
                fat[(index * perSector) + entry] = BinaryPrimitives.ReadUInt32LittleEndian(sector[(4 * entry)..]);
            }
        }

        byte[] directory = Chain(file, fat, firstDirectory, sectorSize, sectorCount, long.MaxValue);
        List<Entry> entries = [];

        for (int offset = 0; offset + 128 <= directory.Length; offset += 128)
        {
            entries.Add(Entry.Parse(directory.AsSpan(offset, 128), shift == 9));
        }

        if (entries.Count == 0 || entries[0].Type != 5)
        {
            throw Damaged("it has no root entry");
        }

        Entry root = entries[0];
        byte[] miniStream = Chain(file, fat, root.Start, sectorSize, sectorCount, root.Size);
        byte[] miniFatBytes = Chain(file, fat, firstMiniFat, sectorSize, sectorCount, long.MaxValue);
        uint[] miniFat = new uint[miniFatBytes.Length / 4];

        for (int index = 0; index < miniFat.Length; index++)
        {
            miniFat[index] = BinaryPrimitives.ReadUInt32LittleEndian(miniFatBytes.AsSpan(4 * index));
        }

        Dictionary<string, byte[]> streams = new(StringComparer.OrdinalIgnoreCase);

        // The tree is walked with a stack and each entry once, so a damaged file cannot loop or overflow.
        Stack<(uint Index, string Folder)> pending = new();
        HashSet<uint> seen = [0];
        pending.Push((root.Child, string.Empty));

        while (pending.Count > 0)
        {
            (uint index, string folder) = pending.Pop();

            if (index == NoStream || index >= entries.Count || seen.Add(index) == false)
            {
                continue;
            }

            Entry entry = entries[(int)index];
            pending.Push((entry.Left, folder));
            pending.Push((entry.Right, folder));
            string path = folder + entry.Name;

            if (entry.Type == 1)
            {
                pending.Push((entry.Child, path + "/"));
            }
            else if (entry.Type == 2)
            {
                if (entry.Size > maxStreamBytes || entry.Size > file.Length)
                {
                    throw new InvalidDataException($"The stream {entry.Name} of the encrypted file holds {entry.Size:N0} bytes, more than the limit set in KalkylLimits.MaxUncompressedBytes.");
                }

                if (entry.Size < MiniStreamCutoff)
                {
                    streams[path] = MiniChain(miniStream, miniFat, entry.Start, entry.Size);
                }
                else
                {
                    streams[path] = Chain(file, fat, entry.Start, sectorSize, sectorCount, entry.Size);
                }
            }
        }

        return streams;
    }

    /// <summary>A version 3 compound file with the streams given by path, storages made for the folders in the paths.</summary>
    public static byte[] Write(IReadOnlyList<(string Path, byte[] Data)> streams)
    {
        // The directory: the root, then a node per storage and stream, children kept per parent.
        List<Node> nodes = [new Node("Root Entry", 5, null)];
        Dictionary<string, int> storages = new(StringComparer.OrdinalIgnoreCase) { [string.Empty] = 0 };

        foreach ((string path, byte[] data) in streams)
        {
            string[] parts = path.Split('/');
            string folder = string.Empty;
            int parent = 0;

            for (int index = 0; index < parts.Length - 1; index++)
            {
                folder += parts[index] + "/";

                if (storages.TryGetValue(folder, out int storage) == false)
                {
                    storage = nodes.Count;
                    nodes.Add(new Node(parts[index], 1, null));
                    nodes[parent].Children.Add(storage);
                    storages[folder] = storage;
                }

                parent = storage;
            }

            nodes[parent].Children.Add(nodes.Count);
            nodes.Add(new Node(parts[^1], 2, data));
        }

        // Small streams go into the mini stream, in 64-byte mini sectors.
        List<byte> miniStream = [];
        List<uint> miniFat = [];

        foreach (Node node in nodes.Where(node => node.Type == 2 && node.Data!.Length < MiniStreamCutoff))
        {
            node.Start = (uint)miniFat.Count;
            int count = (node.Data!.Length + MiniSectorSize - 1) / MiniSectorSize;

            for (int index = 0; index < count; index++)
            {
                miniFat.Add(Next(index, count, miniFat.Count + 1));
            }

            miniStream.AddRange(node.Data);
            miniStream.AddRange(new byte[(count * MiniSectorSize) - node.Data.Length]);

            if (count == 0)
            {
                node.Start = EndOfChain;
            }
        }

        // The sectors: the big streams, the mini stream, the directory and the mini FAT, then the FAT and DIFAT.
        List<byte[]> blocks = [];
        List<uint> fat = [];

        uint Place(byte[] data)
        {
            int count = (data.Length + SectorSize - 1) / SectorSize;

            if (count == 0)
            {
                return EndOfChain;
            }

            uint start = (uint)fat.Count;

            for (int index = 0; index < count; index++)
            {
                fat.Add(Next(index, count, fat.Count + 1));
            }

            blocks.Add(data);

            return start;
        }

        foreach (Node node in nodes.Where(node => node.Type == 2 && node.Data!.Length >= MiniStreamCutoff))
        {
            node.Start = Place(node.Data!);
        }

        nodes[0].Start = Place([.. miniStream]);
        nodes[0].Size = miniStream.Count;
        byte[] miniFatBytes = new byte[Math.Max(1, (miniFat.Count + EntriesPerSector - 1) / EntriesPerSector) * SectorSize];
        miniFatBytes.AsSpan().Fill(0xFF);

        for (int index = 0; index < miniFat.Count; index++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(miniFatBytes.AsSpan(4 * index), miniFat[index]);
        }

        Balance(nodes);
        byte[] directory = new byte[((nodes.Count + 3) / 4) * SectorSize];

        for (int index = 0; index < nodes.Count; index++)
        {
            nodes[index].WriteTo(directory.AsSpan(index * 128, 128));
        }

        for (int index = nodes.Count; index < directory.Length / 128; index++)
        {
            Node.WriteEmpty(directory.AsSpan(index * 128, 128));
        }

        uint firstDirectory = Place(directory);
        uint firstMiniFat = EndOfChain;

        if (miniFat.Count > 0)
        {
            firstMiniFat = Place(miniFatBytes);
        }

        // The FAT covers itself and the DIFAT: grow both until they fit.
        int dataSectors = fat.Count;
        int fatSectors = 1;
        int difatSectors = 0;

        while (true)
        {
            difatSectors = Math.Max(0, (fatSectors - 109 + (EntriesPerSector - 2)) / (EntriesPerSector - 1));
            int needed = (dataSectors + fatSectors + difatSectors + EntriesPerSector - 1) / EntriesPerSector;

            if (needed <= fatSectors)
            {
                break;
            }

            fatSectors = needed;
        }

        uint firstFat = (uint)fat.Count;

        for (int index = 0; index < fatSectors; index++)
        {
            fat.Add(FatSector);
        }

        uint firstDifat = (uint)fat.Count;

        for (int index = 0; index < difatSectors; index++)
        {
            fat.Add(DifatSector);
        }

        byte[] fatBytes = new byte[fatSectors * SectorSize];
        fatBytes.AsSpan().Fill(0xFF);

        for (int index = 0; index < fat.Count; index++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(fatBytes.AsSpan(4 * index), fat[index]);
        }

        byte[] difatBytes = new byte[difatSectors * SectorSize];
        difatBytes.AsSpan().Fill(0xFF);

        for (int index = 109; index < fatSectors; index++)
        {
            int position = index - 109;
            int sector = position / (EntriesPerSector - 1);
            int slot = position % (EntriesPerSector - 1);
            BinaryPrimitives.WriteUInt32LittleEndian(difatBytes.AsSpan((sector * SectorSize) + (4 * slot)), firstFat + (uint)index);
        }

        for (int sector = 0; sector < difatSectors; sector++)
        {
            uint next = EndOfChain;

            if (sector + 1 < difatSectors)
            {
                next = firstDifat + (uint)sector + 1;
            }

            BinaryPrimitives.WriteUInt32LittleEndian(difatBytes.AsSpan((sector * SectorSize) + (4 * (EntriesPerSector - 1))), next);
        }

        byte[] header = new byte[SectorSize];
        Signature.CopyTo(header, 0);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(24), 0x003E);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(26), 3);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(28), 0xFFFE);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(30), 9);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(32), 6);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(44), (uint)fatSectors);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(48), firstDirectory);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(56), MiniStreamCutoff);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(60), firstMiniFat);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(64), (uint)((miniFat.Count + EntriesPerSector - 1) / EntriesPerSector));
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(68), Next(difatSectors == 0, firstDifat));
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(72), (uint)difatSectors);

        for (int index = 0; index < 109; index++)
        {
            uint sector = FreeSector;

            if (index < fatSectors)
            {
                sector = firstFat + (uint)index;
            }

            BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(76 + (4 * index)), sector);
        }

        using MemoryStream output = new();
        output.Write(header);

        foreach (byte[] block in blocks)
        {
            output.Write(block);
            output.Write(new byte[((block.Length + SectorSize - 1) / SectorSize * SectorSize) - block.Length]);
        }

        output.Write(fatBytes);
        output.Write(difatBytes);

        return output.ToArray();
    }

    /// <summary>The next sector of a chain being laid out, or the end of the chain after the last one.</summary>
    private static uint Next(int index, int count, int following)
    {
        if (index == count - 1)
        {
            return EndOfChain;
        }

        return (uint)following;
    }

    private static uint Next(bool none, uint first)
    {
        if (none == true)
        {
            return EndOfChain;
        }

        return first;
    }

    private static InvalidDataException Damaged(string reason)
    {
        return new InvalidDataException($"{KalkylError.DamagedPrefix}: the encrypted workbook's compound file is damaged: {reason}.");
    }

    private static ReadOnlySpan<byte> Sector(byte[] file, uint sector, int sectorSize, long sectorCount)
    {
        if (sector >= sectorCount)
        {
            throw Damaged($"a chain points to sector {sector}, past the end");
        }

        return file.AsSpan((int)((sector + 1L) * sectorSize), sectorSize);
    }

    /// <summary>The bytes of a chain of sectors, at most <paramref name="size"/> of them; a chain that loops or runs past the file is damage.</summary>
    private static byte[] Chain(byte[] file, uint[] fat, uint start, int sectorSize, long sectorCount, long size)
    {
        using MemoryStream bytes = new();
        uint sector = start;
        long visited = 0;

        while (sector != EndOfChain && sector != FreeSector && bytes.Length < size)
        {
            if (sector >= fat.Length || visited > sectorCount)
            {
                throw Damaged("a chain of sectors loops or points outside the file");
            }

            bytes.Write(Sector(file, sector, sectorSize, sectorCount));
            sector = fat[sector];
            visited++;
        }

        if (size != long.MaxValue)
        {
            if (bytes.Length < size)
            {
                throw Damaged("a stream is shorter than its size says");
            }

            bytes.SetLength(size);
        }

        return bytes.ToArray();
    }

    private static byte[] MiniChain(byte[] miniStream, uint[] miniFat, uint start, long size)
    {
        byte[] bytes = new byte[size];
        uint sector = start;
        int written = 0;
        int visited = 0;

        while (written < size)
        {
            if (sector >= miniFat.Length || (long)(sector + 1) * MiniSectorSize > miniStream.Length || visited > miniFat.Length)
            {
                throw Damaged("a small stream's chain loops or points outside the mini stream");
            }

            int count = (int)Math.Min(MiniSectorSize, size - written);
            miniStream.AsSpan((int)(sector * MiniSectorSize), count).CopyTo(bytes.AsSpan(written));
            written += count;
            sector = miniFat[sector];
            visited++;
        }

        return bytes;
    }

    /// <summary>Each storage's children as a red-black tree in MS-CFB's order (shorter names first, then upper case), balanced, with the deepest leaves red.</summary>
    private static void Balance(List<Node> nodes)
    {
        foreach (Node parent in nodes.Where(node => node.Type is 1 or 5))
        {
            List<int> sorted = [.. parent.Children.OrderBy(index => nodes[index].Name.Length).ThenBy(index => nodes[index].Name.ToUpperInvariant(), StringComparer.Ordinal)];
            int depth = 0;

            while ((1 << depth) - 1 < sorted.Count)
            {
                depth++;
            }

            parent.Child = Build(nodes, sorted, 0, sorted.Count - 1, 1, depth);
        }
    }

    private static uint Build(List<Node> nodes, List<int> sorted, int first, int last, int level, int depth)
    {
        if (first > last)
        {
            return NoStream;
        }

        int middle = (first + last + 1) / 2;
        Node node = nodes[sorted[middle]];
        node.Left = Build(nodes, sorted, first, middle - 1, level + 1, depth);
        node.Right = Build(nodes, sorted, middle + 1, last, level + 1, depth);
        node.Red = level == depth && ((1 << depth) - 1) != sorted.Count;

        return (uint)sorted[middle];
    }

    private readonly record struct Entry(string Name, byte Type, uint Left, uint Right, uint Child, uint Start, long Size)
    {
        public static Entry Parse(ReadOnlySpan<byte> entry, bool version3)
        {
            int length = Math.Clamp((int)BinaryPrimitives.ReadUInt16LittleEndian(entry[64..]), 2, 64);
            string name = Encoding.Unicode.GetString(entry[..(length - 2)]);
            long size = (long)BinaryPrimitives.ReadUInt64LittleEndian(entry[120..]);

            // Version 3 files may leave rubbish in the high half of the size.
            if (version3 == true || size < 0)
            {
                size = BinaryPrimitives.ReadUInt32LittleEndian(entry[120..]);
            }

            return new Entry(name, entry[66], BinaryPrimitives.ReadUInt32LittleEndian(entry[68..]), BinaryPrimitives.ReadUInt32LittleEndian(entry[72..]), BinaryPrimitives.ReadUInt32LittleEndian(entry[76..]), BinaryPrimitives.ReadUInt32LittleEndian(entry[116..]), size);
        }
    }

    private sealed class Node(string name, byte type, byte[]? data)
    {
        public string Name { get; } = name;

        public byte Type { get; } = type;

        public byte[]? Data { get; } = data;

        public List<int> Children { get; } = [];

        public uint Left { get; set; } = NoStream;

        public uint Right { get; set; } = NoStream;

        public uint Child { get; set; } = NoStream;

        public uint Start { get; set; } = EndOfChain;

        public long Size { get; set; } = data?.Length ?? 0;

        public bool Red { get; set; }

        public static void WriteEmpty(Span<byte> entry)
        {
            entry.Clear();
            BinaryPrimitives.WriteUInt32LittleEndian(entry[68..], NoStream);
            BinaryPrimitives.WriteUInt32LittleEndian(entry[72..], NoStream);
            BinaryPrimitives.WriteUInt32LittleEndian(entry[76..], NoStream);
        }

        public void WriteTo(Span<byte> entry)
        {
            entry.Clear();
            byte[] name = Encoding.Unicode.GetBytes(Name);
            name.CopyTo(entry);
            BinaryPrimitives.WriteUInt16LittleEndian(entry[64..], (ushort)(name.Length + 2));
            entry[66] = Type;
            entry[67] = 1;

            if (Red == true)
            {
                entry[67] = 0;
            }

            BinaryPrimitives.WriteUInt32LittleEndian(entry[68..], Left);
            BinaryPrimitives.WriteUInt32LittleEndian(entry[72..], Right);
            BinaryPrimitives.WriteUInt32LittleEndian(entry[76..], Child);
            // A storage has no data of its own.
            if (Type != 1)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(entry[116..], Start);
                BinaryPrimitives.WriteUInt64LittleEndian(entry[120..], (ulong)Size);
            }
        }
    }
}
