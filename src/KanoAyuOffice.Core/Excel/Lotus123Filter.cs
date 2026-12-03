using System.Globalization;
using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Excel;

public sealed class Lotus123Filter
{
    private enum LotusVersionKind
    {
        Wk1OrWks,
        Wk3Or123
    }

    public SpreadsheetWorkbookModel LoadWorkbook(string filePath)
    {
        var model = new SpreadsheetWorkbookModel();
        model.Worksheets.Clear();

        if (!File.Exists(filePath))
        {
            return model;
        }

        byte[] raw = File.ReadAllBytes(filePath);
        byte[] data = raw;

        if (Ole2CompoundFile.IsOle2Header(raw))
        {
            var ole = Ole2CompoundFile.Open(raw);
            byte[]? wkStream = ole.GetStream("WK")
                ?? ole.GetStream("Workbook")
                ?? ole.GetStream("CONTENTS")
                ?? ole.Streams.OrderByDescending(s => s.Value.Length).FirstOrDefault().Value;
            if (wkStream != null && wkStream.Length >= 6)
            {
                data = wkStream;
            }
        }

        ParseLotusRecords(data, model);

        if (model.Worksheets.Count == 0)
        {
            model.Worksheets.Add(new SpreadsheetWorksheetModel { Name = "Sheet1" });
        }

        return model;
    }

    public void SaveWk1(SpreadsheetWorkbookModel model, string filePath)
    {
        Encoding cp932 = EncodingInit.GetCp932();
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);

        // BOF (0x0000): Version 0x0406 (WK1)
        WriteRecord(bw, 0x0000, new byte[] { 0x06, 0x04 });

        var ws = model.ActiveSheet;
        foreach (var kv in ws.ColumnWidths)
        {
            if (kv.Key >= 1 && kv.Key <= 256)
            {
                byte[] colRec = new byte[3];
                BitConverter.GetBytes((ushort)(kv.Key - 1)).CopyTo(colRec, 0);
                colRec[2] = (byte)Math.Clamp((int)Math.Round(kv.Value), 1, 240);
                WriteRecord(bw, 0x0008, colRec);
            }
        }

        foreach (var cell in ws.Cells.Values.OrderBy(c => c.Row).ThenBy(c => c.Column))
        {
            if (string.IsNullOrEmpty(cell.Value) && string.IsNullOrEmpty(cell.Formula)) continue;
            ushort col = (ushort)(cell.Column - 1);
            ushort row = (ushort)(cell.Row - 1);

            if (!string.IsNullOrEmpty(cell.Formula))
            {
                double val = double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double d) ? d : 0.0;
                WriteNumberRecord(bw, 0x000E, col, row, val);
                continue;
            }

            if (double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double num))
            {
                if (num >= -32768 && num <= 32767 && Math.Abs(num - Math.Truncate(num)) < 1e-12)
                {
                    using var rm = new MemoryStream();
                    using var rbw = new BinaryWriter(rm);
                    rbw.Write((byte)0xFF);
                    rbw.Write(col);
                    rbw.Write(row);
                    rbw.Write((short)num);
                    WriteRecord(bw, 0x000D, rm.ToArray());
                }
                else
                {
                    WriteNumberRecord(bw, 0x000E, col, row, num);
                }
            }
            else
            {
                char prefix = cell.Alignment switch
                {
                    TextAlignmentKind.Center => '^',
                    TextAlignmentKind.Right => '"',
                    _ => '\''
                };
                byte[] strBytes = cp932.GetBytes(prefix + cell.Value + "\0");
                using var rm = new MemoryStream();
                using var rbw = new BinaryWriter(rm);
                rbw.Write((byte)0xFF);
                rbw.Write(col);
                rbw.Write(row);
                rbw.Write(strBytes);
                WriteRecord(bw, 0x000F, rm.ToArray());
            }
        }

        // EOF (0x0001)
        WriteRecord(bw, 0x0001, Array.Empty<byte>());
        File.WriteAllBytes(filePath, ms.ToArray());
    }

    private static void WriteRecord(BinaryWriter bw, ushort opcode, byte[] payload)
    {
        bw.Write(opcode);
        bw.Write((ushort)payload.Length);
        bw.Write(payload);
    }

    private static void WriteNumberRecord(BinaryWriter bw, ushort opcode, ushort col, ushort row, double value)
    {
        using var ms = new MemoryStream();
        using var rbw = new BinaryWriter(ms);
        rbw.Write((byte)0xFF);
        rbw.Write(col);
        rbw.Write(row);
        rbw.Write(value);
        WriteRecord(bw, opcode, ms.ToArray());
    }

    private static void ParseLotusRecords(byte[] data, SpreadsheetWorkbookModel model)
    {
        var version = LotusVersionKind.Wk1OrWks;
        var sheets = new Dictionary<int, SpreadsheetWorksheetModel>();

        SpreadsheetWorksheetModel GetOrCreateSheet(int sheetIdx)
        {
            if (sheets.TryGetValue(sheetIdx, out var ws)) return ws;
            ws = new SpreadsheetWorksheetModel { Name = sheetIdx == 0 ? "Sheet1" : $"Sheet{sheetIdx + 1}" };
            sheets[sheetIdx] = ws;
            return ws;
        }

        int pos = 0;
        while (pos + 4 <= data.Length)
        {
            ushort opcode = BitConverter.ToUInt16(data, pos);
            ushort length = BitConverter.ToUInt16(data, pos + 2);
            pos += 4;

            if (pos + length > data.Length) break;
            int recStart = pos;
            pos += length;

            if (opcode == 0x0000 && length >= 2)
            {
                ushort bofVer = BitConverter.ToUInt16(data, recStart);
                version = bofVer >= 0x1000 ? LotusVersionKind.Wk3Or123 : LotusVersionKind.Wk1OrWks;
                GetOrCreateSheet(0);
                continue;
            }

            if (opcode == 0x0001)
            {
                break;
            }

            if (version == LotusVersionKind.Wk1OrWks)
            {
                ParseWk1Record(opcode, data, recStart, length, GetOrCreateSheet(0));
            }
            else
            {
                ParseWk3Record(opcode, data, recStart, length, GetOrCreateSheet);
            }
        }

        foreach (var kv in sheets.OrderBy(k => k.Key))
        {
            model.Worksheets.Add(kv.Value);
        }
    }

    private static void ParseWk1Record(ushort opcode, byte[] data, int off, int len, SpreadsheetWorksheetModel ws)
    {
        switch (opcode)
        {
            case 0x0008 when len >= 3: // COLW1
                int colWIdx = BitConverter.ToUInt16(data, off) + 1;
                ws.ColumnWidths[colWIdx] = data[off + 2];
                break;

            case 0x000D when len >= 7: // INTEGER
            {
                byte fmt = data[off];
                int col = BitConverter.ToUInt16(data, off + 1) + 1;
                int row = BitConverter.ToUInt16(data, off + 3) + 1;
                short val = BitConverter.ToInt16(data, off + 5);
                var cell = ws.GetCell(row, col);
                cell.Value = val.ToString(CultureInfo.InvariantCulture);
                cell.Alignment = TextAlignmentKind.Right;
                ApplyWk1Format(fmt, cell);
                break;
            }

            case 0x000E when len >= 13: // NUMBER (IEEE 64-bit)
            {
                byte fmt = data[off];
                int col = BitConverter.ToUInt16(data, off + 1) + 1;
                int row = BitConverter.ToUInt16(data, off + 3) + 1;
                double val = BitConverter.ToDouble(data, off + 5);
                var cell = ws.GetCell(row, col);
                cell.Value = val.ToString("G15", CultureInfo.InvariantCulture);
                cell.Alignment = TextAlignmentKind.Right;
                ApplyWk1Format(fmt, cell);
                break;
            }

            case 0x000F when len >= 6: // LABEL
            {
                byte fmt = data[off];
                int col = BitConverter.ToUInt16(data, off + 1) + 1;
                int row = BitConverter.ToUInt16(data, off + 3) + 1;
                string rawText = DecodeLicsOrSjis(data, off + 5, len - 5);
                var cell = ws.GetCell(row, col);
                SetLabelWithPrefix(cell, rawText);
                ApplyWk1Format(fmt, cell);
                break;
            }

            case 0x0010 when len >= 15: // FORMULA
            {
                byte fmt = data[off];
                int col = BitConverter.ToUInt16(data, off + 1) + 1;
                int row = BitConverter.ToUInt16(data, off + 3) + 1;
                double cachedVal = BitConverter.ToDouble(data, off + 5);
                ushort rpnLen = BitConverter.ToUInt16(data, off + 13);
                var cell = ws.GetCell(row, col);
                cell.Value = double.IsNaN(cachedVal) ? string.Empty : cachedVal.ToString("G15", CultureInfo.InvariantCulture);
                if (15 + rpnLen <= len)
                {
                    string excelFormula = DecompileWk1Rpn(data, off + 15, rpnLen, row, col);
                    if (!string.IsNullOrEmpty(excelFormula)) cell.Formula = "=" + excelFormula;
                }

                cell.Alignment = TextAlignmentKind.Right;
                ApplyWk1Format(fmt, cell);
                break;
            }

            case 0x0033 when len >= 6: // STRING (Formula text result)
            {
                int col = BitConverter.ToUInt16(data, off + 1) + 1;
                int row = BitConverter.ToUInt16(data, off + 3) + 1;
                ws.GetCell(row, col).Value = DecodeLicsOrSjis(data, off + 5, len - 5);
                break;
            }
        }
    }

    private static void ParseWk3Record(
        ushort opcode,
        byte[] data,
        int off,
        int len,
        Func<int, SpreadsheetWorksheetModel> getSheet)
    {
        switch (opcode)
        {
            case 0x001B when len >= 3: // SHEETNAME
            {
                int sheetIdx = data[off];
                string name = DecodeLmbcs(data, off + 1, len - 1);
                if (!string.IsNullOrWhiteSpace(name))
                {
                    getSheet(sheetIdx).Name = name;
                }

                break;
            }

            case 0x0007 when len >= 4: // COLW (WK3)
            {
                int colIdx = data[off] + 1;
                int sheetIdx = data[off + 1];
                int width = data[off + 2];
                getSheet(sheetIdx).ColumnWidths[colIdx] = width;
                break;
            }

            case 0x0016 when len >= 5: // LABEL (WK3/123 LMBCS)
            {
                int row = BitConverter.ToUInt16(data, off) + 1;
                int sheetIdx = data[off + 2];
                int col = data[off + 3] + 1;
                string rawText = DecodeLmbcs(data, off + 4, len - 4);
                var cell = getSheet(sheetIdx).GetCell(row, col);
                SetLabelWithPrefix(cell, rawText);
                break;
            }

            case 0x0017 when len >= 14: // NUMBER (80-bit IEEE 754 Extended Float)
            {
                int row = BitConverter.ToUInt16(data, off) + 1;
                int sheetIdx = data[off + 2];
                int col = data[off + 3] + 1;
                double val = Decode80BitFloat(data, off + 4);
                var cell = getSheet(sheetIdx).GetCell(row, col);
                cell.Value = double.IsNaN(val) ? "0" : val.ToString("G15", CultureInfo.InvariantCulture);
                cell.Alignment = TextAlignmentKind.Right;
                break;
            }

            case 0x0018 when len >= 6: // NUMBER (16-bit Lotus Small Number)
            {
                int row = BitConverter.ToUInt16(data, off) + 1;
                int sheetIdx = data[off + 2];
                int col = data[off + 3] + 1;
                ushort rawSmall = BitConverter.ToUInt16(data, off + 4);
                double val = DecodeLotusSmallNumber(rawSmall);
                var cell = getSheet(sheetIdx).GetCell(row, col);
                cell.Value = val.ToString("G15", CultureInfo.InvariantCulture);
                cell.Alignment = TextAlignmentKind.Right;
                break;
            }

            case 0x0019 when len >= 14: // FORMULA (WK3/123)
            {
                int row = BitConverter.ToUInt16(data, off) + 1;
                int sheetIdx = data[off + 2];
                int col = data[off + 3] + 1;
                double cachedVal = Decode80BitFloat(data, off + 4);
                var cell = getSheet(sheetIdx).GetCell(row, col);
                cell.Value = double.IsNaN(cachedVal) ? string.Empty : cachedVal.ToString("G15", CultureInfo.InvariantCulture);
                if (len > 14)
                {
                    string formula = DecompileWk3Rpn(data, off + 14, len - 14, row, col);
                    if (!string.IsNullOrEmpty(formula)) cell.Formula = "=" + formula;
                }

                cell.Alignment = TextAlignmentKind.Right;
                break;
            }

            case 0x001A when len >= 5: // STRING (Formula string result WK3)
            {
                int row = BitConverter.ToUInt16(data, off) + 1;
                int sheetIdx = data[off + 2];
                int col = data[off + 3] + 1;
                getSheet(sheetIdx).GetCell(row, col).Value = DecodeLmbcs(data, off + 4, len - 4);
                break;
            }
        }
    }

    public static double Decode80BitFloat(byte[] data, int offset)
    {
        if (offset + 10 > data.Length) return 0.0;

        ulong mantissa = BitConverter.ToUInt64(data, offset);
        ushort expSign = BitConverter.ToUInt16(data, offset + 8);
        bool sign = (expSign & 0x8000) != 0;
        int exp = expSign & 0x7FFF;

        if (exp == 0 && mantissa == 0) return 0.0;
        if (exp == 0x7FFF) return double.NaN;

        int unbiased = exp - 16383;
        double value = (mantissa / Math.Pow(2.0, 63)) * Math.Pow(2.0, unbiased);
        return sign ? -value : value;
    }

    public static double DecodeLotusSmallNumber(ushort raw)
    {
        if ((raw & 0x0001) == 0)
        {
            short signed = (short)raw;
            return signed >> 1;
        }

        int scaleCode = (raw >> 1) & 0x0F;
        short val = (short)(raw & 0xFFE0);
        int mantissa = val >> 5;

        return scaleCode switch
        {
            0 => mantissa * 100.0,
            1 => mantissa * 10.0,
            2 => mantissa,
            3 => mantissa / 10.0,
            4 => mantissa / 100.0,
            5 => mantissa / 1000.0,
            6 => mantissa / 10000.0,
            _ => mantissa / Math.Pow(10, Math.Max(0, scaleCode - 2))
        };
    }

    private static void SetLabelWithPrefix(SpreadsheetCellModel cell, string rawText)
    {
        if (string.IsNullOrEmpty(rawText))
        {
            cell.Value = string.Empty;
            return;
        }

        char first = rawText[0];
        if (first is '\'' or '"' or '^' or '\\')
        {
            cell.Alignment = first switch
            {
                '"' => TextAlignmentKind.Right,
                '^' => TextAlignmentKind.Center,
                _ => TextAlignmentKind.Left
            };
            cell.Value = rawText.Substring(1);
            return;
        }

        cell.Value = rawText;
    }

    private static void ApplyWk1Format(byte fmt, SpreadsheetCellModel cell)
    {
        if (fmt == 0xFF) return;
        int kind = (fmt >> 4) & 0x07;
        int dec = fmt & 0x0F;
        cell.NumberFormat = kind switch
        {
            0 => dec == 0 ? "0" : "0." + new string('0', Math.Min(6, dec)),
            1 => "0.00E+00",
            2 => dec == 0 ? "\"$\"#,##0" : "\"$\"#,##0." + new string('0', Math.Min(6, dec)),
            3 => dec == 0 ? "0%" : "0." + new string('0', Math.Min(4, dec)) + "%",
            4 => dec == 0 ? "#,##0" : "#,##0." + new string('0', Math.Min(6, dec)),
            7 when dec is 2 or 3 or 4 => "yyyy/mm/dd",
            7 when dec is 7 or 8 => "h:mm",
            _ => string.Empty
        };
    }

    public static string DecodeLicsOrSjis(byte[] data, int off, int len)
    {
        int end = off;
        while (end < off + len && data[end] != 0) end++;
        int actualLen = end - off;
        if (actualLen <= 0) return string.Empty;

        bool hasNonAscii = false;
        bool hasSjisPair = false;
        for (int i = off; i < end; i++)
        {
            byte b = data[i];
            if (b >= 0x80)
            {
                hasNonAscii = true;
                if (((b >= 0x81 && b <= 0x9F) || (b >= 0xE0 && b <= 0xEF)) && i + 1 < end)
                {
                    byte b2 = data[i + 1];
                    if ((b2 >= 0x40 && b2 <= 0x7E) || (b2 >= 0x80 && b2 <= 0xFC))
                    {
                        hasSjisPair = true;
                        i++;
                    }
                }
            }
        }

        if (!hasNonAscii) return Encoding.ASCII.GetString(data, off, actualLen);
        if (hasSjisPair) return EncodingInit.GetCp932().GetString(data, off, actualLen);

        var sb = new StringBuilder(actualLen);
        for (int i = off; i < end; i++)
        {
            byte b = data[i];
            sb.Append(b < 0x80 ? (char)b : MapLicsChar(b));
        }

        return sb.ToString();
    }

    public static string DecodeLmbcs(byte[] data, int off, int len)
    {
        int end = off;
        while (end < off + len && data[end] != 0) end++;
        if (end <= off) return string.Empty;

        Encoding cp932 = EncodingInit.GetCp932();
        Encoding cp1252 = EncodingInit.GetCp1252();
        var sb = new StringBuilder();
        var sjisBuf = new List<byte>();

        void FlushSjis()
        {
            if (sjisBuf.Count == 0) return;
            sb.Append(cp932.GetString(sjisBuf.ToArray()));
            sjisBuf.Clear();
        }

        int i = off;
        while (i < end)
        {
            byte b = data[i];
            if (b is >= 0x01 and <= 0x1F)
            {
                if (b == 0x10 && i + 2 < end) // Group 16: Japanese Shift-JIS double-byte
                {
                    sjisBuf.Add(data[i + 1]);
                    sjisBuf.Add(data[i + 2]);
                    i += 3;
                    continue;
                }

                FlushSjis();
                if (b == 0x0F && i + 1 < end) // Group 15: Western LICS/CP1252
                {
                    sb.Append(cp1252.GetString(new[] { data[i + 1] }));
                    i += 2;
                    continue;
                }

                i += 2;
                continue;
            }

            if (b < 0x80)
            {
                FlushSjis();
                sb.Append((char)b);
                i++;
                continue;
            }

            if (b >= 0xA1 && b <= 0xDF)
            {
                sjisBuf.Add(b);
                i++;
                continue;
            }

            FlushSjis();
            sb.Append(MapLicsChar(b));
            i++;
        }

        FlushSjis();
        return sb.ToString();
    }

    private static char MapLicsChar(byte b)
    {
        return b switch
        {
            0x9A => 'é', 0x9B => 'è', 0x9E => 'ä', 0x9F => 'ü',
            0xA0 => '\u00A0', 0xA3 => '£', 0xA5 => '¥', 0xA7 => '§',
            0xA9 => '©', 0xB0 => '°', 0xB1 => '±', 0xB5 => 'µ',
            0xC4 => 'Ä', 0xD6 => 'Ö', 0xDC => 'Ü', 0xDF => 'ß',
            0xE4 => 'ä', 0xF6 => 'ö', 0xFC => 'ü',
            _ => EncodingInit.GetCp1252().GetString(new[] { b })[0]
        };
    }

    private static string DecompileWk1Rpn(byte[] data, int off, int len, int curRow, int curCol)
    {
        var stack = new Stack<string>();
        int pos = off;
        int end = off + len;

        while (pos < end)
        {
            byte op = data[pos++];
            if (op == 0x03) break; // Return

            if (op == 0x00 && pos + 8 <= end) // Const double
            {
                double d = BitConverter.ToDouble(data, pos);
                pos += 8;
                stack.Push(d.ToString("G15", CultureInfo.InvariantCulture));
            }
            else if (op == 0x01 && pos + 4 <= end) // Variable (cell ref)
            {
                ushort rawC = BitConverter.ToUInt16(data, pos);
                ushort rawR = BitConverter.ToUInt16(data, pos + 2);
                pos += 4;
                stack.Push(FormatLotusRef(rawC, rawR, curCol, curRow));
            }
            else if (op == 0x02 && pos + 8 <= end) // Range ref
            {
                ushort c1 = BitConverter.ToUInt16(data, pos);
                ushort r1 = BitConverter.ToUInt16(data, pos + 2);
                ushort c2 = BitConverter.ToUInt16(data, pos + 4);
                ushort r2 = BitConverter.ToUInt16(data, pos + 6);
                pos += 8;
                stack.Push($"{FormatLotusRef(c1, r1, curCol, curRow)}:{FormatLotusRef(c2, r2, curCol, curRow)}");
            }
            else if (op == 0x04) // Paren
            {
                if (stack.Count > 0) stack.Push($"({stack.Pop()})");
            }
            else if (op == 0x05 && pos + 2 <= end) // Int16 const
            {
                short s = BitConverter.ToInt16(data, pos);
                pos += 2;
                stack.Push(s.ToString(CultureInfo.InvariantCulture));
            }
            else if (op == 0x06) // String const
            {
                int strEnd = pos;
                while (strEnd < end && data[strEnd] != 0) strEnd++;
                string txt = DecodeLicsOrSjis(data, pos, strEnd - pos);
                pos = strEnd < end ? strEnd + 1 : end;
                stack.Push($"\"{txt}\"");
            }
            else if (!ApplyLotusOpcode(op, data, ref pos, end, stack, false))
            {
                break;
            }
        }

        return stack.Count > 0 ? stack.Pop() : string.Empty;
    }

    private static string DecompileWk3Rpn(byte[] data, int off, int len, int curRow, int curCol)
    {
        var stack = new Stack<string>();
        int pos = off;
        int end = off + len;

        while (pos < end)
        {
            byte op = data[pos++];
            if (op == 0x03) break;

            if (op == 0x00 && pos + 10 <= end) // 80-bit float
            {
                double d = Decode80BitFloat(data, pos);
                pos += 10;
                stack.Push(d.ToString("G15", CultureInfo.InvariantCulture));
            }
            else if (op == 0x01 && pos + 4 <= end)
            {
                ushort rawR = BitConverter.ToUInt16(data, pos);
                byte s = data[pos + 2];
                byte rawC = data[pos + 3];
                pos += 4;
                stack.Push(FormatLotusRef((ushort)(rawC | ((s & 0x80) != 0 ? 0 : 0x8000)), rawR, curCol, curRow));
            }
            else if (op == 0x02 && pos + 8 <= end)
            {
                ushort r1 = BitConverter.ToUInt16(data, pos);
                byte s1 = data[pos + 2];
                byte c1 = data[pos + 3];
                ushort r2 = BitConverter.ToUInt16(data, pos + 4);
                byte s2 = data[pos + 6];
                byte c2 = data[pos + 7];
                pos += 8;
                stack.Push($"{FormatLotusRef(c1, r1, curCol, curRow)}:{FormatLotusRef(c2, r2, curCol, curRow)}");
            }
            else if (op == 0x05 && pos + 2 <= end)
            {
                ushort small = BitConverter.ToUInt16(data, pos);
                pos += 2;
                stack.Push(DecodeLotusSmallNumber(small).ToString("G15", CultureInfo.InvariantCulture));
            }
            else if (op == 0x06)
            {
                int strEnd = pos;
                while (strEnd < end && data[strEnd] != 0) strEnd++;
                string txt = DecodeLmbcs(data, pos, strEnd - pos);
                pos = strEnd < end ? strEnd + 1 : end;
                stack.Push($"\"{txt}\"");
            }
            else if (!ApplyLotusOpcode(op, data, ref pos, end, stack, true))
            {
                break;
            }
        }

        return stack.Count > 0 ? stack.Pop() : string.Empty;
    }

    private static string FormatLotusRef(ushort rawCol, ushort rawRow, int curCol, int curRow)
    {
        bool colRel = (rawCol & 0x8000) != 0;
        bool rowRel = (rawRow & 0x8000) != 0;

        int cVal = rawCol & 0x3FFF;
        if ((rawCol & 0x4000) != 0) cVal -= 0x4000;
        int rVal = rawRow & 0x3FFF;
        if ((rawRow & 0x4000) != 0) rVal -= 0x4000;

        int col = colRel ? Math.Max(1, curCol + cVal) : Math.Max(1, cVal + 1);
        int row = rowRel ? Math.Max(1, curRow + rVal) : Math.Max(1, rVal + 1);

        string colPart = FormulaEvaluator.ToCellReference(1, col).TrimEnd('1');
        return $"{(colRel ? "" : "$")}{colPart}{(rowRel ? "" : "$")}{row}";
    }

    private static bool ApplyLotusOpcode(byte op, byte[] data, ref int pos, int end, Stack<string> stack, bool isWk3)
    {
        switch (op)
        {
            case 0x04:
                if (stack.Count > 0) stack.Push($"({stack.Pop()})");
                return true;
            case 0x08:
                if (stack.Count > 0) stack.Push($"-{stack.Pop()}");
                return true;
            case 0x09 or 0x0A or 0x0B or 0x0C or 0x0D or 0x0E or 0x0F or 0x10 or 0x11 or 0x12 or 0x13 or 0x14:
            {
                if (stack.Count < 2) return false;
                string r = stack.Pop();
                string l = stack.Pop();
                string sym = op switch
                {
                    0x09 => "+", 0x0A => "-", 0x0B => "*", 0x0C => "/",
                    0x0D => "^", 0x0E => "=", 0x0F => "<>", 0x10 => "<=",
                    0x11 => ">=", 0x12 => "<", 0x13 => ">", _ => "&"
                };
                stack.Push($"{l}{sym}{r}");
                return true;
            }
        }

        var (fnName, fixedArgs, hasVarArgCount) = MapLotusFunction(op);
        if (string.IsNullOrEmpty(fnName))
        {
            return false;
        }

        int argCount = fixedArgs;
        if (hasVarArgCount)
        {
            if (pos >= end) return false;
            argCount = data[pos++];
        }

        var args = new List<string>(argCount);
        for (int i = 0; i < argCount; i++)
        {
            args.Add(stack.Count > 0 ? stack.Pop() : "0");
        }

        args.Reverse();
        stack.Push($"{fnName}({string.Join(",", args)})");
        return true;
    }

    private static (string Name, int FixedArgs, bool HasVarArgByte) MapLotusFunction(byte op)
    {
        return op switch
        {
            0x1F => ("NA", 0, false),
            0x21 => ("ABS", 1, false),
            0x22 => ("INT", 1, false),
            0x23 => ("SQRT", 1, false),
            0x24 => ("LOG10", 1, false),
            0x25 => ("LN", 1, false),
            0x26 => ("PI", 0, false),
            0x27 => ("SIN", 1, false),
            0x28 => ("COS", 1, false),
            0x29 => ("TAN", 1, false),
            0x2A => ("ATAN2", 2, false),
            0x2B => ("ATAN", 1, false),
            0x2C => ("ASIN", 1, false),
            0x2D => ("ACOS", 1, false),
            0x2E => ("EXP", 1, false),
            0x2F => ("MOD", 2, false),
            0x30 => ("CHOOSE", 0, true),
            0x31 => ("ISNA", 1, false),
            0x32 => ("ISERROR", 1, false),
            0x33 => ("FALSE", 0, false),
            0x34 => ("TRUE", 0, false),
            0x35 => ("RAND", 0, false),
            0x36 => ("DATE", 3, false),
            0x37 => ("TODAY", 0, false),
            0x38 => ("PMT", 3, false),
            0x39 => ("PV", 3, false),
            0x3A => ("FV", 3, false),
            0x3B => ("IF", 3, false),
            0x3C => ("DAY", 1, false),
            0x3D => ("MONTH", 1, false),
            0x3E => ("YEAR", 1, false),
            0x3F => ("ROUND", 2, false),
            0x40 => ("TIME", 3, false),
            0x41 => ("HOUR", 1, false),
            0x42 => ("MINUTE", 1, false),
            0x43 => ("SECOND", 1, false),
            0x44 => ("ISNUMBER", 1, false),
            0x45 => ("ISTEXT", 1, false),
            0x46 => ("LEN", 1, false),
            0x49 => ("MID", 3, false),
            0x4A => ("LEFT", 2, false),
            0x4B => ("RIGHT", 2, false),
            0x50 => ("SUM", 0, true),
            0x51 => ("AVERAGE", 0, true),
            0x52 => ("COUNT", 0, true),
            0x53 => ("MIN", 0, true),
            0x54 => ("MAX", 0, true),
            0x55 => ("VAR.P", 0, true),
            0x56 => ("STDEV.P", 0, true),
            0x57 => ("NPV", 2, false),
            0x58 => ("IRR", 2, false),
            0x59 => ("HLOOKUP", 3, false),
            0x5A => ("VLOOKUP", 3, false),
            0x5D => ("INDEX", 3, false),
            0x62 => ("NOW", 0, false),
            _ => (string.Empty, 0, false)
        };
    }
}
