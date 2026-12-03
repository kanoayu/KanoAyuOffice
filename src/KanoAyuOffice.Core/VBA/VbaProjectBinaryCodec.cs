using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.Core.VBA;

public static class VbaProjectBinaryCodec
{
    public static byte[] Decompress(byte[] compressed)
    {
        if (compressed == null || compressed.Length == 0)
        {
            return Array.Empty<byte>();
        }

        if (compressed[0] != 0x01)
        {
            return compressed;
        }

        using var outMs = new MemoryStream();
        int pos = 1;

        while (pos + 2 <= compressed.Length)
        {
            ushort header = BitConverter.ToUInt16(compressed, pos);
            pos += 2;

            int chunkDataSize = (header & 0x0FFF) + 1;
            bool isCompressed = (header & 0x8000) != 0;
            int chunkEnd = Math.Min(compressed.Length, pos + chunkDataSize);

            if (!isCompressed)
            {
                int rawLen = Math.Min(4096, chunkEnd - pos);
                if (rawLen > 0)
                {
                    outMs.Write(compressed, pos, rawLen);
                }

                pos = chunkEnd;
                continue;
            }

            var chunkOut = new List<byte>(4096);
            while (pos < chunkEnd)
            {
                byte flagByte = compressed[pos++];
                for (int bit = 0; bit < 8; bit++)
                {
                    if (pos >= chunkEnd)
                    {
                        break;
                    }

                    bool isCopyToken = ((flagByte >> bit) & 1) != 0;
                    if (!isCopyToken)
                    {
                        chunkOut.Add(compressed[pos++]);
                        continue;
                    }

                    if (pos + 2 > chunkEnd)
                    {
                        pos = chunkEnd;
                        break;
                    }

                    ushort token = BitConverter.ToUInt16(compressed, pos);
                    pos += 2;

                    int decompressedPos = chunkOut.Count;
                    int bitCount = 4;
                    while ((1 << bitCount) < decompressedPos && bitCount < 12)
                    {
                        bitCount++;
                    }

                    int lengthMask = 0xFFFF >> bitCount;
                    int offsetMask = ~lengthMask & 0xFFFF;
                    int length = (token & lengthMask) + 3;
                    int offset = ((token & offsetMask) >> (16 - bitCount)) + 1;

                    int copyStart = decompressedPos - offset;
                    if (copyStart < 0)
                    {
                        break;
                    }

                    for (int k = 0; k < length; k++)
                    {
                        chunkOut.Add(chunkOut[copyStart + k]);
                    }
                }
            }

            if (chunkOut.Count > 0)
            {
                outMs.Write(chunkOut.ToArray(), 0, chunkOut.Count);
            }

            pos = chunkEnd;
        }

        return outMs.ToArray();
    }

    public static byte[] Compress(byte[] raw)
    {
        if (raw == null || raw.Length == 0)
        {
            return new byte[] { 0x01 };
        }

        using var ms = new MemoryStream();
        ms.WriteByte(0x01);

        int pos = 0;
        while (pos < raw.Length)
        {
            int chunkLen = Math.Min(4096, raw.Length - pos);
            using var chunkMs = new MemoryStream();

            int cPos = pos;
            int cEnd = pos + chunkLen;
            while (cPos < cEnd)
            {
                int batch = Math.Min(8, cEnd - cPos);
                chunkMs.WriteByte(0x00); // all literals
                chunkMs.Write(raw, cPos, batch);
                cPos += batch;
            }

            byte[] chunkData = chunkMs.ToArray();
            ushort header = (ushort)(0xB000 | ((chunkData.Length - 1) & 0x0FFF));
            ms.Write(BitConverter.GetBytes(header), 0, 2);
            ms.Write(chunkData, 0, chunkData.Length);
            pos += chunkLen;
        }

        return ms.ToArray();
    }

    public static byte[] BuildProjectBinary(List<VbaModuleModel> modules)
    {
        var ole = new Ole2CompoundFile();
        Encoding cp932 = EncodingInit.GetCp932();

        using var dirMs = new MemoryStream();
        using (var bw = new BinaryWriter(dirMs))
        {
            WriteDirRecord(bw, 0x0003, BitConverter.GetBytes((ushort)932));

            foreach (var mod in modules)
            {
                string safeName = string.IsNullOrWhiteSpace(mod.Name) ? "Module1" : mod.Name.Trim();
                byte[] nameCp = cp932.GetBytes(safeName);
                byte[] nameUni = Encoding.Unicode.GetBytes(safeName);

                WriteDirRecord(bw, 0x0019, nameCp);
                WriteDirRecord(bw, 0x0047, nameUni);
                WriteDirRecord(bw, 0x001A, nameCp);
                WriteDirRecord(bw, 0x0032, nameUni);
                WriteDirRecord(bw, 0x0031, BitConverter.GetBytes(0));
                WriteDirRecord(bw, mod.Kind == VbaModuleKind.Standard ? (ushort)0x0021 : (ushort)0x0022, Array.Empty<byte>());
                WriteDirRecord(bw, 0x002B, Array.Empty<byte>());

                string codeWithAttr = $"Attribute VB_Name = \"{safeName}\"\r\n{mod.Code}";
                ole.SetStream("VBA/" + safeName, Compress(cp932.GetBytes(codeWithAttr)));
            }
        }

        ole.SetStream("VBA/dir", Compress(dirMs.ToArray()));
        ole.SetStream("PROJECT", cp932.GetBytes("ID=\"{00000000-0000-0000-0000-000000000000}\"\r\n"));
        return ole.ToArray();
    }

    private static void WriteDirRecord(BinaryWriter bw, ushort id, byte[] payload)
    {
        bw.Write(id);
        bw.Write((uint)payload.Length);
        if (payload.Length > 0)
        {
            bw.Write(payload);
        }
    }

    public static List<VbaModuleModel> ExtractModules(byte[]? vbaProjectBytes)
    {
        var modules = new List<VbaModuleModel>();
        if (vbaProjectBytes == null || vbaProjectBytes.Length < 512 || !Ole2CompoundFile.IsOle2Header(vbaProjectBytes))
        {
            return modules;
        }

        try
        {
            var ole = Ole2CompoundFile.Open(vbaProjectBytes);
            string dirPath = ole.Streams.Keys.FirstOrDefault(k =>
                k.Equals("VBA/dir", StringComparison.OrdinalIgnoreCase) ||
                k.Equals("_VBA_PROJECT_CUR/VBA/dir", StringComparison.OrdinalIgnoreCase) ||
                k.EndsWith("/VBA/dir", StringComparison.OrdinalIgnoreCase)) ?? string.Empty;

            if (string.IsNullOrEmpty(dirPath))
            {
                return modules;
            }

            string vbaFolder = dirPath.Substring(0, dirPath.Length - 3);
            byte[]? dirRaw = ole.GetStream(dirPath);
            if (dirRaw == null || dirRaw.Length == 0)
            {
                return modules;
            }

            byte[] dirBytes = Decompress(dirRaw);
            var parsedDir = ParseDirStream(dirBytes, out int codePage);
            Encoding enc = EncodingInit.GetCodePage(codePage);

            foreach (var entry in parsedDir)
            {
                string streamPath = vbaFolder + entry.StreamName;
                byte[]? modStream = ole.GetStream(streamPath);
                if (modStream == null || entry.TextOffset >= modStream.Length)
                {
                    continue;
                }

                byte[] slice = new byte[modStream.Length - entry.TextOffset];
                Buffer.BlockCopy(modStream, entry.TextOffset, slice, 0, slice.Length);
                byte[] codeBytes = Decompress(slice);
                string code = enc.GetString(codeBytes);

                code = StripAttributeHeaderLines(code);
                modules.Add(new VbaModuleModel
                {
                    Name = entry.ModuleName,
                    Kind = entry.Kind,
                    Code = code
                });
            }
        }
        catch
        {
        }

        return modules;
    }

    private sealed class DirModuleEntry
    {
        public string ModuleName { get; set; } = string.Empty;
        public string StreamName { get; set; } = string.Empty;
        public int TextOffset { get; set; }
        public VbaModuleKind Kind { get; set; } = VbaModuleKind.Standard;
    }

    private static List<DirModuleEntry> ParseDirStream(byte[] dir, out int codePage)
    {
        codePage = 932;
        var list = new List<DirModuleEntry>();
        DirModuleEntry? current = null;
        int pos = 0;

        while (pos + 6 <= dir.Length)
        {
            ushort id = BitConverter.ToUInt16(dir, pos);
            uint size = BitConverter.ToUInt32(dir, pos + 2);
            pos += 6;

            if (id == 0x0009)
            {
                pos += 4; // PROJECTVERSION has fixed 4+2 layout
                continue;
            }

            int len = (int)Math.Min(size, (uint)(dir.Length - pos));
            switch (id)
            {
                case 0x0003: // PROJECTCODEPAGE
                    if (len >= 2) codePage = BitConverter.ToUInt16(dir, pos);
                    break;

                case 0x0019: // MODULENAME
                    if (current != null && !string.IsNullOrEmpty(current.ModuleName))
                    {
                        list.Add(current);
                    }

                    current = new DirModuleEntry
                    {
                        ModuleName = EncodingInit.GetCodePage(codePage).GetString(dir, pos, len)
                    };
                    break;

                case 0x0047: // MODULENAMEUNICODE
                    if (current != null && len >= 2)
                    {
                        current.ModuleName = Encoding.Unicode.GetString(dir, pos, len).TrimEnd('\0');
                    }
                    break;

                case 0x001A: // MODULESTREAMNAME
                    if (current != null)
                    {
                        current.StreamName = EncodingInit.GetCodePage(codePage).GetString(dir, pos, len);
                    }
                    break;

                case 0x0032: // MODULESTREAMNAMEUNICODE
                    if (current != null && len >= 2)
                    {
                        current.StreamName = Encoding.Unicode.GetString(dir, pos, len).TrimEnd('\0');
                    }
                    break;

                case 0x0031: // MODULEOFFSET
                    if (current != null && len >= 4)
                    {
                        current.TextOffset = BitConverter.ToInt32(dir, pos);
                    }
                    break;

                case 0x0021: // MODULETYPE Standard
                    if (current != null) current.Kind = VbaModuleKind.Standard;
                    break;

                case 0x0022: // MODULETYPE Class/Document
                    if (current != null) current.Kind = VbaModuleKind.Class;
                    break;

                case 0x002B: // MODULE TERMINATOR
                    if (current != null && !string.IsNullOrEmpty(current.ModuleName))
                    {
                        list.Add(current);
                        current = null;
                    }
                    break;
            }

            pos += len;
        }

        if (current != null && !string.IsNullOrEmpty(current.ModuleName))
        {
            list.Add(current);
        }

        return list;
    }

    private static string StripAttributeHeaderLines(string code)
    {
        var lines = code.Replace("\r\n", "\n").Split('\n');
        var kept = lines.Where(l => !l.TrimStart().StartsWith("Attribute VB_", StringComparison.OrdinalIgnoreCase));
        return string.Join(Environment.NewLine, kept).Trim();
    }
}
