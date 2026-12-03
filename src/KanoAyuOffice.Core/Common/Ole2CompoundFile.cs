using System.IO;
using System.Text;

namespace KanoAyuOffice.Core.Common;

public enum Ole2EntryKind : byte
{
    Unallocated = 0,
    Storage = 1,
    Stream = 2,
    Root = 5
}

public sealed class Ole2DirectoryEntry
{
    public int Id { get; set; }
    public string Name { get; set; } = string.Empty;
    public string FullPath { get; set; } = string.Empty;
    public Ole2EntryKind Kind { get; set; }
    public int LeftSiblingId { get; set; } = -1;
    public int RightSiblingId { get; set; } = -1;
    public int ChildId { get; set; } = -1;
    public uint StartSector { get; set; }
    public ulong StreamSize { get; set; }
}

public sealed class Ole2CompoundFile
{
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FreeSect = 0xFFFFFFFF;
    private const uint FatSect = 0xFFFFFFFD;
    private const uint DifSect = 0xFFFFFFFC;
    private const int NoStream = -1;

    private static readonly byte[] MagicBytes = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    private readonly Dictionary<string, byte[]> _streams = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<Ole2DirectoryEntry> _entries = new();

    public IReadOnlyDictionary<string, byte[]> Streams => _streams;
    public IReadOnlyList<Ole2DirectoryEntry> Entries => _entries;

    public static bool IsOle2Header(byte[] data)
    {
        if (data == null || data.Length < 8)
        {
            return false;
        }

        for (int i = 0; i < 8; i++)
        {
            if (data[i] != MagicBytes[i])
            {
                return false;
            }
        }

        return true;
    }

    public static bool IsOle2File(string filePath)
    {
        if (!File.Exists(filePath))
        {
            return false;
        }

        var header = new byte[8];
        using var fs = File.OpenRead(filePath);
        int read = fs.Read(header, 0, 8);
        return read == 8 && IsOle2Header(header);
    }

    public static Ole2CompoundFile Open(string filePath)
    {
        return Open(File.ReadAllBytes(filePath));
    }

    public static Ole2CompoundFile Open(byte[] rawBytes)
    {
        var file = new Ole2CompoundFile();
        file.Parse(rawBytes);
        return file;
    }

    public byte[]? GetStream(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return null;
        }

        string norm = NormalizePath(path);
        if (_streams.TryGetValue(norm, out var data))
        {
            return data;
        }

        return null;
    }

    public bool HasStream(string path)
    {
        return GetStream(path) != null;
    }

    public void SetStream(string path, byte[] data)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return;
        }

        string norm = NormalizePath(path);
        _streams[norm] = data ?? Array.Empty<byte>();
    }

    public IEnumerable<string> GetStreamNamesInStorage(string storagePrefix)
    {
        string prefix = NormalizePath(storagePrefix);
        if (!string.IsNullOrEmpty(prefix) && !prefix.EndsWith('/'))
        {
            prefix += "/";
        }

        foreach (var key in _streams.Keys)
        {
            if (string.IsNullOrEmpty(prefix))
            {
                yield return key;
                continue;
            }

            if (key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                yield return key.Substring(prefix.Length);
            }
        }
    }

    public void Save(string filePath)
    {
        byte[] bytes = ToArray();
        File.WriteAllBytes(filePath, bytes);
    }

    public byte[] ToArray()
    {
        const int sectorSize = 512;
        const int miniSectorSize = 64;
        const int miniCutoff = 4096;

        var rootNode = BuildTreeFromStreams();
        var orderedNodes = new List<WriteNode>();
        FlattenNodesWithBalancedTree(rootNode, orderedNodes);

        var miniStreamMs = new MemoryStream();
        var miniFat = new List<uint>();
        var largeStreams = new List<(WriteNode Node, byte[] Data)>();

        foreach (var node in orderedNodes)
        {
            if (node.Kind != Ole2EntryKind.Stream)
            {
                continue;
            }

            if (node.Data.Length == 0)
            {
                node.StartSector = EndOfChain;
                node.StreamSize = 0;
                continue;
            }

            if (node.Data.Length < miniCutoff)
            {
                int firstMiniSect = miniFat.Count;
                int miniSectCount = (node.Data.Length + miniSectorSize - 1) / miniSectorSize;
                for (int i = 0; i < miniSectCount; i++)
                {
                    uint next = (i == miniSectCount - 1) ? EndOfChain : (uint)(firstMiniSect + i + 1);
                    miniFat.Add(next);
                }

                miniStreamMs.Write(node.Data, 0, node.Data.Length);
                int pad = miniSectCount * miniSectorSize - node.Data.Length;
                if (pad > 0)
                {
                    miniStreamMs.Write(new byte[pad], 0, pad);
                }

                node.StartSector = (uint)firstMiniSect;
                node.StreamSize = (ulong)node.Data.Length;
            }
            else
            {
                largeStreams.Add((node, node.Data));
            }
        }

        byte[] miniStreamBytes = miniStreamMs.ToArray();
        rootNode.StreamSize = (ulong)miniStreamBytes.Length;

        var sectorBlobs = new List<byte[]>();
        var fat = new List<uint>();

        uint AllocateChain(byte[] payload)
        {
            if (payload.Length == 0)
            {
                return EndOfChain;
            }

            uint firstSect = (uint)sectorBlobs.Count;
            int count = (payload.Length + sectorSize - 1) / sectorSize;
            for (int i = 0; i < count; i++)
            {
                var block = new byte[sectorSize];
                int offset = i * sectorSize;
                int copyLen = Math.Min(sectorSize, payload.Length - offset);
                Buffer.BlockCopy(payload, offset, block, 0, copyLen);
                sectorBlobs.Add(block);

                uint next = (i == count - 1) ? EndOfChain : (firstSect + (uint)i + 1);
                fat.Add(next);
            }

            return firstSect;
        }

        rootNode.StartSector = AllocateChain(miniStreamBytes);

        foreach (var item in largeStreams)
        {
            item.Node.StartSector = AllocateChain(item.Data);
            item.Node.StreamSize = (ulong)item.Data.Length;
        }

        uint firstMiniFatSect = EndOfChain;
        uint miniFatSectCount = 0;
        if (miniFat.Count > 0)
        {
            var miniFatBytes = new byte[miniFat.Count * 4];
            for (int i = 0; i < miniFat.Count; i++)
            {
                BitConverter.GetBytes(miniFat[i]).CopyTo(miniFatBytes, i * 4);
            }

            firstMiniFatSect = AllocateChain(miniFatBytes);
            miniFatSectCount = (uint)((miniFatBytes.Length + sectorSize - 1) / sectorSize);
        }

        int dirEntryCount = orderedNodes.Count;
        int dirEntriesPadded = ((dirEntryCount + 3) / 4) * 4;
        var dirBytes = new byte[dirEntriesPadded * 128];
        for (int i = 0; i < orderedNodes.Count; i++)
        {
            WriteDirectoryEntry(dirBytes, i * 128, orderedNodes[i]);
        }

        for (int i = orderedNodes.Count; i < dirEntriesPadded; i++)
        {
            WriteEmptyDirectoryEntry(dirBytes, i * 128);
        }

        uint firstDirSect = AllocateChain(dirBytes);

        int intsPerSector = sectorSize / 4;
        int fatSectorsNeeded = Math.Max(1, (fat.Count + intsPerSector - 1) / intsPerSector);
        while (true)
        {
            int totalEntries = fat.Count + fatSectorsNeeded;
            int difatSectors = fatSectorsNeeded > 109 ? (fatSectorsNeeded - 109 + intsPerSector - 2) / (intsPerSector - 1) : 0;
            totalEntries += difatSectors;
            int needed = (totalEntries + intsPerSector - 1) / intsPerSector;
            if (needed <= fatSectorsNeeded)
            {
                break;
            }

            fatSectorsNeeded = needed;
        }

        int finalDifatSectors = fatSectorsNeeded > 109 ? (fatSectorsNeeded - 109 + intsPerSector - 2) / (intsPerSector - 1) : 0;
        var fatSectorIds = new List<uint>();
        for (int i = 0; i < fatSectorsNeeded; i++)
        {
            fatSectorIds.Add((uint)sectorBlobs.Count);
            sectorBlobs.Add(new byte[sectorSize]);
            fat.Add(FatSect);
        }

        uint firstDifatSect = EndOfChain;
        var difatSectorIds = new List<uint>();
        for (int i = 0; i < finalDifatSectors; i++)
        {
            uint id = (uint)sectorBlobs.Count;
            if (i == 0)
            {
                firstDifatSect = id;
            }

            difatSectorIds.Add(id);
            sectorBlobs.Add(new byte[sectorSize]);
            fat.Add(DifSect);
        }

        for (int s = 0; s < fatSectorsNeeded; s++)
        {
            byte[] buf = sectorBlobs[(int)fatSectorIds[s]];
            for (int j = 0; j < intsPerSector; j++)
            {
                int idx = s * intsPerSector + j;
                uint val = idx < fat.Count ? fat[idx] : FreeSect;
                BitConverter.GetBytes(val).CopyTo(buf, j * 4);
            }
        }

        for (int d = 0; d < finalDifatSectors; d++)
        {
            byte[] buf = sectorBlobs[(int)difatSectorIds[d]];
            for (int j = 0; j < intsPerSector - 1; j++)
            {
                int fatIdx = 109 + d * (intsPerSector - 1) + j;
                uint val = fatIdx < fatSectorIds.Count ? fatSectorIds[fatIdx] : FreeSect;
                BitConverter.GetBytes(val).CopyTo(buf, j * 4);
            }

            uint nextDifat = (d + 1 < difatSectorIds.Count) ? difatSectorIds[d + 1] : EndOfChain;
            BitConverter.GetBytes(nextDifat).CopyTo(buf, (intsPerSector - 1) * 4);
        }

        var header = new byte[sectorSize];
        Buffer.BlockCopy(MagicBytes, 0, header, 0, 8);
        BitConverter.GetBytes((ushort)0x003E).CopyTo(header, 0x18);
        BitConverter.GetBytes((ushort)0x0003).CopyTo(header, 0x1A);
        BitConverter.GetBytes((ushort)0xFFFE).CopyTo(header, 0x1C);
        BitConverter.GetBytes((ushort)0x0009).CopyTo(header, 0x1E);
        BitConverter.GetBytes((ushort)0x0006).CopyTo(header, 0x20);
        BitConverter.GetBytes((uint)fatSectorsNeeded).CopyTo(header, 0x2C);
        BitConverter.GetBytes(firstDirSect).CopyTo(header, 0x30);
        BitConverter.GetBytes((uint)miniCutoff).CopyTo(header, 0x38);
        BitConverter.GetBytes(firstMiniFatSect).CopyTo(header, 0x3C);
        BitConverter.GetBytes(miniFatSectCount).CopyTo(header, 0x40);
        BitConverter.GetBytes(firstDifatSect).CopyTo(header, 0x44);
        BitConverter.GetBytes((uint)finalDifatSectors).CopyTo(header, 0x48);

        for (int i = 0; i < 109; i++)
        {
            uint val = i < fatSectorIds.Count ? fatSectorIds[i] : FreeSect;
            BitConverter.GetBytes(val).CopyTo(header, 0x4C + i * 4);
        }

        using var outMs = new MemoryStream(header.Length + sectorBlobs.Count * sectorSize);
        outMs.Write(header, 0, header.Length);
        foreach (var sec in sectorBlobs)
        {
            outMs.Write(sec, 0, sec.Length);
        }

        return outMs.ToArray();
    }

    private void Parse(byte[] raw)
    {
        if (!IsOle2Header(raw) || raw.Length < 512)
        {
            throw new InvalidDataException("有効な OLE2 Compound File ではありません。");
        }

        ushort majorVersion = BitConverter.ToUInt16(raw, 0x1A);
        ushort sectorShift = BitConverter.ToUInt16(raw, 0x1E);
        ushort miniSectorShift = BitConverter.ToUInt16(raw, 0x20);
        int sectorSize = 1 << sectorShift;
        int miniSectorSize = 1 << miniSectorShift;

        if (majorVersion != 3 && majorVersion != 4)
        {
            sectorSize = 512;
        }

        uint totalFatSectors = BitConverter.ToUInt32(raw, 0x2C);
        uint firstDirSector = BitConverter.ToUInt32(raw, 0x30);
        uint miniCutoff = BitConverter.ToUInt32(raw, 0x38);
        uint firstMiniFatSector = BitConverter.ToUInt32(raw, 0x3C);
        uint firstDifatSector = BitConverter.ToUInt32(raw, 0x44);
        uint totalDifatSectors = BitConverter.ToUInt32(raw, 0x48);

        var fatSectors = new List<uint>();
        for (int i = 0; i < 109 && fatSectors.Count < totalFatSectors; i++)
        {
            uint sect = BitConverter.ToUInt32(raw, 0x4C + i * 4);
            if (sect < 0xFFFFFFFA)
            {
                fatSectors.Add(sect);
            }
        }

        uint difatCurr = firstDifatSector;
        uint difatVisited = 0;
        int difatEntriesPerSector = (sectorSize / 4) - 1;

        while (difatCurr < 0xFFFFFFFA && difatVisited < totalDifatSectors && fatSectors.Count < totalFatSectors)
        {
            int offset = GetSectorOffset(difatCurr, sectorSize);
            if (offset + sectorSize > raw.Length)
            {
                break;
            }

            for (int i = 0; i < difatEntriesPerSector && fatSectors.Count < totalFatSectors; i++)
            {
                uint sect = BitConverter.ToUInt32(raw, offset + i * 4);
                if (sect < 0xFFFFFFFA)
                {
                    fatSectors.Add(sect);
                }
            }

            difatCurr = BitConverter.ToUInt32(raw, offset + difatEntriesPerSector * 4);
            difatVisited++;
        }

        var fat = new List<uint>(fatSectors.Count * (sectorSize / 4));
        foreach (uint fatSect in fatSectors)
        {
            int offset = GetSectorOffset(fatSect, sectorSize);
            if (offset + sectorSize > raw.Length)
            {
                continue;
            }

            int count = sectorSize / 4;
            for (int i = 0; i < count; i++)
            {
                fat.Add(BitConverter.ToUInt32(raw, offset + i * 4));
            }
        }

        byte[] dirBytes = ReadSectorChain(raw, fat, firstDirSector, sectorSize);
        int entryCount = dirBytes.Length / 128;

        for (int i = 0; i < entryCount; i++)
        {
            int off = i * 128;
            ushort nameLen = BitConverter.ToUInt16(dirBytes, off + 64);
            var kind = (Ole2EntryKind)dirBytes[off + 66];
            int leftId = BitConverter.ToInt32(dirBytes, off + 68);
            int rightId = BitConverter.ToInt32(dirBytes, off + 72);
            int childId = BitConverter.ToInt32(dirBytes, off + 76);
            uint startSect = BitConverter.ToUInt32(dirBytes, off + 116);
            ulong streamSize = majorVersion == 3
                ? BitConverter.ToUInt32(dirBytes, off + 120)
                : BitConverter.ToUInt64(dirBytes, off + 120);

            string name = string.Empty;
            if (nameLen >= 2 && nameLen <= 64)
            {
                name = Encoding.Unicode.GetString(dirBytes, off, nameLen - 2);
            }

            _entries.Add(new Ole2DirectoryEntry
            {
                Id = i,
                Name = name,
                Kind = kind,
                LeftSiblingId = leftId,
                RightSiblingId = rightId,
                ChildId = childId,
                StartSector = startSect,
                StreamSize = streamSize
            });
        }

        if (_entries.Count == 0)
        {
            return;
        }

        var root = _entries[0];
        byte[] miniStream = root.StartSector < 0xFFFFFFFA
            ? ReadSectorChain(raw, fat, root.StartSector, sectorSize, (long)root.StreamSize)
            : Array.Empty<byte>();

        var miniFat = new List<uint>();
        if (firstMiniFatSector < 0xFFFFFFFA)
        {
            byte[] miniFatBytes = ReadSectorChain(raw, fat, firstMiniFatSector, sectorSize);
            for (int i = 0; i + 4 <= miniFatBytes.Length; i += 4)
            {
                miniFat.Add(BitConverter.ToUInt32(miniFatBytes, i));
            }
        }

        var visited = new HashSet<int>();
        if (root.ChildId >= 0)
        {
            TraverseTree(root.ChildId, string.Empty, visited, raw, fat, miniStream, miniFat, sectorSize, miniSectorSize, miniCutoff);
        }
    }

    private void TraverseTree(
        int entryId,
        string prefix,
        HashSet<int> visited,
        byte[] raw,
        List<uint> fat,
        byte[] miniStream,
        List<uint> miniFat,
        int sectorSize,
        int miniSectorSize,
        uint miniCutoff)
    {
        if (entryId < 0 || entryId >= _entries.Count || !visited.Add(entryId))
        {
            return;
        }

        var entry = _entries[entryId];
        if (entry.Kind == Ole2EntryKind.Unallocated)
        {
            return;
        }

        TraverseTree(entry.LeftSiblingId, prefix, visited, raw, fat, miniStream, miniFat, sectorSize, miniSectorSize, miniCutoff);

        string cleanName = CleanEntryName(entry.Name);
        string fullPath = string.IsNullOrEmpty(prefix) ? cleanName : $"{prefix}/{cleanName}";
        entry.FullPath = fullPath;

        if (entry.Kind == Ole2EntryKind.Stream)
        {
            byte[] streamData = ReadEntryData(entry, raw, fat, miniStream, miniFat, sectorSize, miniSectorSize, miniCutoff);
            _streams[fullPath] = streamData;
        }
        else if (entry.Kind == Ole2EntryKind.Storage && entry.ChildId >= 0)
        {
            TraverseTree(entry.ChildId, fullPath, visited, raw, fat, miniStream, miniFat, sectorSize, miniSectorSize, miniCutoff);
        }

        TraverseTree(entry.RightSiblingId, prefix, visited, raw, fat, miniStream, miniFat, sectorSize, miniSectorSize, miniCutoff);
    }

    private static string CleanEntryName(string name)
    {
        if (string.IsNullOrEmpty(name))
        {
            return string.Empty;
        }

        return name.TrimEnd('\0');
    }

    private static byte[] ReadEntryData(
        Ole2DirectoryEntry entry,
        byte[] raw,
        List<uint> fat,
        byte[] miniStream,
        List<uint> miniFat,
        int sectorSize,
        int miniSectorSize,
        uint miniCutoff)
    {
        if (entry.StreamSize == 0 || entry.StartSector >= 0xFFFFFFFA)
        {
            return Array.Empty<byte>();
        }

        long targetLen = (long)Math.Min(entry.StreamSize, (ulong)raw.Length * 2);
        if (entry.StreamSize < miniCutoff && miniStream.Length > 0 && miniFat.Count > 0)
        {
            return ReadMiniChain(miniStream, miniFat, entry.StartSector, miniSectorSize, targetLen);
        }

        return ReadSectorChain(raw, fat, entry.StartSector, sectorSize, targetLen);
    }

    private static byte[] ReadSectorChain(byte[] raw, List<uint> fat, uint startSector, int sectorSize, long maxLen = -1)
    {
        if (startSector >= 0xFFFFFFFA)
        {
            return Array.Empty<byte>();
        }

        using var ms = new MemoryStream();
        var seen = new HashSet<uint>();
        uint current = startSector;
        int maxSectors = (raw.Length / sectorSize) + 2;

        while (current < 0xFFFFFFFA && seen.Add(current) && seen.Count <= maxSectors)
        {
            int offset = GetSectorOffset(current, sectorSize);
            if (offset < 0 || offset >= raw.Length)
            {
                break;
            }

            int copyLen = Math.Min(sectorSize, raw.Length - offset);
            ms.Write(raw, offset, copyLen);

            if (maxLen >= 0 && ms.Length >= maxLen)
            {
                break;
            }

            if (current >= (uint)fat.Count)
            {
                break;
            }

            current = fat[(int)current];
        }

        byte[] result = ms.ToArray();
        if (maxLen >= 0 && result.Length > maxLen)
        {
            Array.Resize(ref result, (int)maxLen);
        }

        return result;
    }

    private static byte[] ReadMiniChain(byte[] miniStream, List<uint> miniFat, uint startSector, int miniSectorSize, long maxLen)
    {
        using var ms = new MemoryStream();
        var seen = new HashSet<uint>();
        uint current = startSector;
        int maxSectors = (miniStream.Length / miniSectorSize) + 2;

        while (current < 0xFFFFFFFA && seen.Add(current) && seen.Count <= maxSectors)
        {
            long offset = (long)current * miniSectorSize;
            if (offset < 0 || offset >= miniStream.Length)
            {
                break;
            }

            int copyLen = (int)Math.Min(miniSectorSize, miniStream.Length - offset);
            ms.Write(miniStream, (int)offset, copyLen);

            if (maxLen >= 0 && ms.Length >= maxLen)
            {
                break;
            }

            if (current >= (uint)miniFat.Count)
            {
                break;
            }

            current = miniFat[(int)current];
        }

        byte[] result = ms.ToArray();
        if (maxLen >= 0 && result.Length > maxLen)
        {
            Array.Resize(ref result, (int)maxLen);
        }

        return result;
    }

    private static int GetSectorOffset(uint sector, int sectorSize)
    {
        return (int)((long)(sector + 1) * sectorSize);
    }

    private static string NormalizePath(string path)
    {
        return path.Replace('\\', '/').Trim('/');
    }

    private sealed class WriteNode
    {
        public int Id { get; set; }
        public string Name { get; set; } = string.Empty;
        public Ole2EntryKind Kind { get; set; }
        public byte[] Data { get; set; } = Array.Empty<byte>();
        public List<WriteNode> Children { get; } = new();
        public int LeftSiblingId { get; set; } = NoStream;
        public int RightSiblingId { get; set; } = NoStream;
        public int ChildId { get; set; } = NoStream;
        public uint StartSector { get; set; } = EndOfChain;
        public ulong StreamSize { get; set; }
    }

    private WriteNode BuildTreeFromStreams()
    {
        var root = new WriteNode
        {
            Name = "Root Entry",
            Kind = Ole2EntryKind.Root
        };

        foreach (var kvp in _streams)
        {
            string[] parts = NormalizePath(kvp.Key).Split('/', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0)
            {
                continue;
            }

            var current = root;
            for (int i = 0; i < parts.Length - 1; i++)
            {
                string dirName = parts[i];
                var sub = current.Children.FirstOrDefault(c => c.Kind == Ole2EntryKind.Storage && c.Name.Equals(dirName, StringComparison.OrdinalIgnoreCase));
                if (sub == null)
                {
                    sub = new WriteNode { Name = dirName, Kind = Ole2EntryKind.Storage };
                    current.Children.Add(sub);
                }

                current = sub;
            }

            string streamName = parts[^1];
            var existing = current.Children.FirstOrDefault(c => c.Kind == Ole2EntryKind.Stream && c.Name.Equals(streamName, StringComparison.OrdinalIgnoreCase));
            if (existing != null)
            {
                existing.Data = kvp.Value;
            }
            else
            {
                current.Children.Add(new WriteNode
                {
                    Name = streamName,
                    Kind = Ole2EntryKind.Stream,
                    Data = kvp.Value
                });
            }
        }

        return root;
    }

    private static void FlattenNodesWithBalancedTree(WriteNode node, List<WriteNode> list)
    {
        node.Id = list.Count;
        list.Add(node);

        if (node.Children.Count == 0)
        {
            return;
        }

        var sorted = node.Children.OrderBy(c => c.Name, Comparer<string>.Create(CompareOleNames)).ToList();
        foreach (var child in sorted)
        {
            FlattenNodesWithBalancedTree(child, list);
        }

        node.ChildId = BuildBalancedTree(sorted, 0, sorted.Count - 1);
    }

    private static int BuildBalancedTree(List<WriteNode> sorted, int lo, int hi)
    {
        if (lo > hi)
        {
            return NoStream;
        }

        int mid = lo + (hi - lo) / 2;
        var node = sorted[mid];
        node.LeftSiblingId = BuildBalancedTree(sorted, lo, mid - 1);
        node.RightSiblingId = BuildBalancedTree(sorted, mid + 1, hi);
        return node.Id;
    }

    private static int CompareOleNames(string a, string b)
    {
        if (a.Length != b.Length)
        {
            return a.Length.CompareTo(b.Length);
        }

        return string.Compare(a.ToUpperInvariant(), b.ToUpperInvariant(), StringComparison.Ordinal);
    }

    private static void WriteDirectoryEntry(byte[] buffer, int offset, WriteNode node)
    {
        string trimmed = node.Name.Length > 31 ? node.Name.Substring(0, 31) : node.Name;
        byte[] nameBytes = Encoding.Unicode.GetBytes(trimmed);
        Buffer.BlockCopy(nameBytes, 0, buffer, offset, nameBytes.Length);
        BitConverter.GetBytes((ushort)(nameBytes.Length + 2)).CopyTo(buffer, offset + 64);
        buffer[offset + 66] = (byte)node.Kind;
        buffer[offset + 67] = 1; // Black node
        BitConverter.GetBytes(node.LeftSiblingId).CopyTo(buffer, offset + 68);
        BitConverter.GetBytes(node.RightSiblingId).CopyTo(buffer, offset + 72);
        BitConverter.GetBytes(node.ChildId).CopyTo(buffer, offset + 76);
        BitConverter.GetBytes(node.StartSector).CopyTo(buffer, offset + 116);
        BitConverter.GetBytes((uint)node.StreamSize).CopyTo(buffer, offset + 120);
    }

    private static void WriteEmptyDirectoryEntry(byte[] buffer, int offset)
    {
        BitConverter.GetBytes(NoStream).CopyTo(buffer, offset + 68);
        BitConverter.GetBytes(NoStream).CopyTo(buffer, offset + 72);
        BitConverter.GetBytes(NoStream).CopyTo(buffer, offset + 76);
        BitConverter.GetBytes(FreeSect).CopyTo(buffer, offset + 116);
    }
}

public sealed class OleSummaryInfo
{
    public string Title { get; set; } = string.Empty;
    public string Subject { get; set; } = string.Empty;
    public string Author { get; set; } = string.Empty;
}

public static class OlePropertySetHelper
{
    private static readonly byte[] SummaryFmtId =
    {
        0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10,
        0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3, 0xD9
    };

    public static OleSummaryInfo ReadSummaryInfo(byte[]? streamData)
    {
        var info = new OleSummaryInfo();
        if (streamData == null || streamData.Length < 48)
        {
            return info;
        }

        try
        {
            uint numSections = BitConverter.ToUInt32(streamData, 24);
            if (numSections == 0 || streamData.Length < 28 + 20)
            {
                return info;
            }

            int secOffset = (int)BitConverter.ToUInt32(streamData, 28 + 16);
            if (secOffset < 0 || secOffset + 8 > streamData.Length)
            {
                return info;
            }

            uint propCount = BitConverter.ToUInt32(streamData, secOffset + 4);
            int codePage = 932;
            var props = new List<(uint Id, int Offset)>();

            for (uint i = 0; i < propCount; i++)
            {
                int entryPos = secOffset + 8 + (int)i * 8;
                if (entryPos + 8 > streamData.Length)
                {
                    break;
                }

                uint pid = BitConverter.ToUInt32(streamData, entryPos);
                int pOff = secOffset + (int)BitConverter.ToUInt32(streamData, entryPos + 4);
                props.Add((pid, pOff));

                if (pid == 1 && pOff + 6 <= streamData.Length)
                {
                    ushort vt = BitConverter.ToUInt16(streamData, pOff);
                    if (vt == 2)
                    {
                        codePage = BitConverter.ToUInt16(streamData, pOff + 4);
                    }
                }
            }

            Encoding enc = EncodingInit.GetCodePage(codePage);
            foreach (var (pid, pOff) in props)
            {
                if (pOff < 0 || pOff + 8 > streamData.Length)
                {
                    continue;
                }

                ushort vt = BitConverter.ToUInt16(streamData, pOff);
                string text = ReadPropertyString(streamData, pOff, vt, enc);
                if (string.IsNullOrEmpty(text))
                {
                    continue;
                }

                if (pid == 2) info.Title = text;
                else if (pid == 3) info.Subject = text;
                else if (pid == 4) info.Author = text;
            }
        }
        catch
        {
        }

        return info;
    }

    public static byte[] BuildSummaryInfo(string title, string author = "KanoAyuOffice")
    {
        byte[] titleBytes = Encoding.UTF8.GetBytes((title ?? string.Empty) + "\0");
        byte[] authorBytes = Encoding.UTF8.GetBytes((author ?? string.Empty) + "\0");
        int titlePadded = ((titleBytes.Length + 3) / 4) * 4;
        int authorPadded = ((authorBytes.Length + 3) / 4) * 4;

        using var secMs = new MemoryStream();
        using var secBw = new BinaryWriter(secMs);

        const int propCount = 3;
        int headerLen = 8 + propCount * 8;
        int offCp = headerLen;
        int offTitle = offCp + 8;
        int offAuthor = offTitle + 8 + titlePadded;
        int totalSecSize = offAuthor + 8 + authorPadded;

        secBw.Write((uint)totalSecSize);
        secBw.Write((uint)propCount);

        secBw.Write((uint)1); secBw.Write((uint)offCp);
        secBw.Write((uint)2); secBw.Write((uint)offTitle);
        secBw.Write((uint)4); secBw.Write((uint)offAuthor);

        secBw.Write((uint)2); secBw.Write((uint)65001);

        secBw.Write((uint)30);
        secBw.Write((uint)titleBytes.Length);
        secBw.Write(titleBytes);
        for (int i = titleBytes.Length; i < titlePadded; i++) secBw.Write((byte)0);

        secBw.Write((uint)30);
        secBw.Write((uint)authorBytes.Length);
        secBw.Write(authorBytes);
        for (int i = authorBytes.Length; i < authorPadded; i++) secBw.Write((byte)0);

        byte[] sectionBytes = secMs.ToArray();

        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);
        bw.Write((ushort)0xFFFE);
        bw.Write((ushort)0);
        bw.Write((uint)0x00020501);
        bw.Write(new byte[16]);
        bw.Write((uint)1);
        bw.Write(SummaryFmtId);
        bw.Write((uint)48);
        bw.Write(sectionBytes);
        return ms.ToArray();
    }

    private static string ReadPropertyString(byte[] data, int offset, ushort vt, Encoding enc)
    {
        if (vt == 30) // VT_LPSTR
        {
            int byteCount = BitConverter.ToInt32(data, offset + 4);
            if (byteCount <= 0 || offset + 8 + byteCount > data.Length)
            {
                return string.Empty;
            }

            return enc.GetString(data, offset + 8, byteCount).TrimEnd('\0');
        }

        if (vt == 31) // VT_LPWSTR
        {
            int charCount = BitConverter.ToInt32(data, offset + 4);
            int byteCount = charCount * 2;
            if (byteCount <= 0 || offset + 8 + byteCount > data.Length)
            {
                return string.Empty;
            }

            return Encoding.Unicode.GetString(data, offset + 8, byteCount).TrimEnd('\0');
        }

        return string.Empty;
    }
}
