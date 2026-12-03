using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using KanoAyuOffice.Core.Addins;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.VBA;
using KanoAyuOffice.Core.Word;
using KanoAyuOffice.Core.Word.Layout;
using KanoAyuOffice.UI.Controls;
using KanoAyuOffice.UI.Workspaces;

namespace KanoAyuOffice.Tests;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        EncodingInit.Initialize();
        Console.WriteLine("=== KanoAyuOffice v6.2 総合自動検証テスト ===");

        string tempDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "_test_tmp");
        Directory.CreateDirectory(tempDir);

        try
        {
            string docxPath = RunWordTests(tempDir);
            var wb = RunExcelFormulaTests();
            string xlsxOut = RunExcelIoTests(tempDir);
            string pptxOut = RunPowerPointTests(tempDir);
            RunVbaTests();
            RunRealFileTests(tempDir);
            RunV61ExcelFeatureTests(tempDir);
            RunWordPressAndAddinTests(tempDir);
            RunV62FeatureTests(tempDir);
            RunWpfUiTests(docxPath, xlsxOut, pptxOut, wb);

            Console.WriteLine("\nALL TESTS PASSED 100%!");
            Console.WriteLine("🎉【全10カテゴリ検証合格】KanoAyuOffice v6.2 Coreエンジン & WPF UI起動は完全正常です！");
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition)
        {
            throw new Exception($"[ASSERT FAIL] {message}");
        }
    }

    private static string RunWordTests(string tempDir)
    {
        Console.WriteLine("[1/7] Word 互換 I/O (.docx, .docm, .dotx, .doc, .rtf, .jtd, .jfw) 検証...");
        var wordDoc = new WordDocumentModel
        {
            Title = "統合テスト文書",
            Author = "KanoAyu"
        };
        wordDoc.Section.HeaderText = "テストヘッダー {Page}/{TotalPages}";
        wordDoc.Section.FooterText = "KanoAyuOffice Footer";

        var p1 = new WordParagraphModel { Alignment = TextAlignmentKind.Center, HeadingLevel = HeadingLevelKind.Heading1 };
        p1.Runs.Add(new WordRunModel { Text = "第1章 見出しタイトル", IsBold = true, FontSizePt = 20, FontFamily = "Yu Gothic UI", TextColorHex = "185ABD" });
        wordDoc.Paragraphs.Add(p1);
        wordDoc.Blocks.Add(p1);

        var p2 = new WordParagraphModel { IsBullet = true, ListMarkerText = "• " };
        p2.Runs.Add(new WordRunModel { Text = "日本語テキストと", FontSizePt = 11 });
        p2.Runs.Add(new WordRunModel { Text = "太字イタリック", IsBold = true, IsItalic = true, Underline = UnderlineKind.Double, FontSizePt = 11 });
        wordDoc.Paragraphs.Add(p2);
        wordDoc.Blocks.Add(p2);

        var wTable = new WordTableModel { RowCount = 2, ColumnCount = 2 };
        wTable.Rows.Add(new List<WordTableCellModel> { new() { Text = "項目", IsBold = true, BackgroundColorHex = "E8EEF5" }, new() { Text = "値", IsBold = true, BackgroundColorHex = "E8EEF5" } });
        wTable.Rows.Add(new List<WordTableCellModel> { new() { Text = "互換率" }, new() { Text = "高互換 100%" } });
        wordDoc.Tables.Add(wTable);
        wordDoc.Blocks.Add(wTable);

        wordDoc.WordArts.Add(new WordWordArtModel { Text = "KanoAyu Art", Preset = WordArtPresetKind.Rainbow, FontSizePt = 28 });
        wordDoc.Blocks.Add(wordDoc.WordArts[0]);
        wordDoc.VbaModules.Add(new VbaModuleModel { Name = "Module1", Code = "Sub WordTestMacro()\n    ActiveDocument.Paragraphs.Add \"MacroAppended\"\nEnd Sub" });

        string docxPath = Path.Combine(tempDir, "test.docx");
        WordDocumentIO.Save(wordDoc, docxPath);
        var loadedDocx = WordDocumentIO.Load(docxPath);
        Assert(loadedDocx.Paragraphs.Any(p => p.FullText.Contains("見出しタイトル")), ".docx 見出し読み込み失敗");
        Assert(loadedDocx.Tables.Count == 1 && loadedDocx.Tables[0].Rows[1][1].Text == "高互換 100%", ".docx テーブルセル読み込み失敗");

        string dotxPath = Path.Combine(tempDir, "test.dotx");
        WordDocumentIO.Save(wordDoc, dotxPath);
        var loadedDotx = WordDocumentIO.Load(dotxPath);
        Assert(loadedDotx.Section.HeaderText.Contains("テストヘッダー") && loadedDotx.WordArts.Count == 1, ".dotx ヘッダー/WordArt失敗");

        string docmPath = Path.Combine(tempDir, "test.docm");
        WordDocumentIO.Save(wordDoc, docmPath);
        var loadedDocm = WordDocumentIO.Load(docmPath);
        Assert(loadedDocm.VbaModules.Count > 0, ".docm VBA保持失敗");

        string docPath = Path.Combine(tempDir, "test.doc");
        WordDocumentIO.Save(wordDoc, docPath);
        var loadedDoc = WordDocumentIO.Load(docPath);
        Assert(loadedDoc.Paragraphs.Any(p => p.FullText.Contains("見出しタイトル")), ".doc バイナリ往復失敗");
        Assert(loadedDoc.Tables.Count >= 1 && loadedDoc.Tables[0].Rows.Count >= 2, ".doc テーブル復元失敗");

        string rtfPath = Path.Combine(tempDir, "test.rtf");
        WordDocumentIO.Save(wordDoc, rtfPath);
        var loadedRtf = WordDocumentIO.Load(rtfPath);
        Assert(loadedRtf.Paragraphs.Any(p => p.FullText.Contains("見出しタイトル")), ".rtf 日本語往復失敗");
        Assert(loadedRtf.Tables.Count >= 1, ".rtf テーブル復元失敗");

        string jtdPath = Path.Combine(tempDir, "test.jtd");
        WordDocumentIO.Save(wordDoc, jtdPath);
        var loadedJtd = WordDocumentIO.Load(jtdPath);
        Assert(loadedJtd.Paragraphs.Any(p => p.FullText.Contains("見出しタイトル")), ".jtd 一太郎OLE2往復失敗");

        string jfwPath = Path.Combine(tempDir, "legacy.jfw");
        byte[] jfwBuf = new byte[512];
        Encoding.ASCII.GetBytes("JFW 1.0").CopyTo(jfwBuf, 0);
        byte[] jfwText = EncodingInit.GetCp932().GetBytes("一太郎旧形式テスト本文\r\n2行目");
        byte[] jfwAll = jfwBuf.Concat(jfwText).ToArray();
        File.WriteAllBytes(jfwPath, jfwAll);
        var loadedJfw = WordDocumentIO.Load(jfwPath);
        Assert(loadedJfw.Paragraphs.Any(p => p.FullText.Contains("一太郎旧形式テスト本文")), ".jfw レガシー一太郎読み込み失敗");

        var layout = LayoutEngine.CalculateLayout(loadedDocx);
        Assert(layout.Pages.Count >= 1 && layout.Pages[0].Blocks.OfType<TableLayout>().Any(), "LayoutEngine テーブル配置失敗");
        Console.WriteLine("  -> Word全形式 (.docx/.docm/.dotx/.doc/.rtf/.jtd/.jfw) & Layout 合格!");
        return docxPath;
    }

    private static SpreadsheetWorkbookModel RunExcelFormulaTests()
    {
        Console.WriteLine("[2/7] Excel 2024 関数エンジン (250+関数/スピル/表示形式) 検証...");
        var wb = new SpreadsheetWorkbookModel();
        var ws = wb.ActiveSheet;
        ws.Name = "Sales";
        ws.SetCellValue(1, 1, "商品"); ws.SetCellValue(1, 2, "部門"); ws.SetCellValue(1, 3, "売上");
        ws.SetCellValue(2, 1, "Laptop"); ws.SetCellValue(2, 2, "PC"); ws.SetCellValue(2, 3, "120000");
        ws.SetCellValue(3, 1, "Mouse"); ws.SetCellValue(3, 2, "Acc"); ws.SetCellValue(3, 3, "3500");
        ws.SetCellValue(4, 1, "Monitor"); ws.SetCellValue(4, 2, "PC"); ws.SetCellValue(4, 3, "45000");
        ws.SetCellValue(5, 1, "Cable"); ws.SetCellValue(5, 2, "Acc"); ws.SetCellValue(5, 3, "1200");

        var ws2 = new SpreadsheetWorksheetModel { Name = "Master" };
        ws2.SetCellValue(1, 1, "Target");
        ws2.SetCellValue(1, 2, "50000");
        wb.Worksheets.Add(ws2);

        Assert(FormulaEvaluator.Evaluate("=XLOOKUP(\"Monitor\", A2:A5, C2:C5, \"None\")", ws, wb) == "45000", "XLOOKUP 失敗");
        Assert(FormulaEvaluator.Evaluate("=XMATCH(\"Mouse\", A2:A5)", ws, wb) == "2", "XMATCH 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUMIFS(C2:C5, B2:B5, \"PC\", C2:C5, \">40000\")", ws, wb) == "165000", "SUMIFS 失敗");
        Assert(FormulaEvaluator.Evaluate("=COUNTIFS(B2:B5, \"Acc\")", ws, wb) == "2", "COUNTIFS 失敗");
        Assert(FormulaEvaluator.Evaluate("=IFS(C2>100000, \"S\", C2>50000, \"A\", TRUE, \"B\")", ws, wb) == "S", "IFS 失敗");
        Assert(FormulaEvaluator.Evaluate("=SWITCH(B3, \"PC\", 1, \"Acc\", 2, 0)", ws, wb) == "2", "SWITCH 失敗");
        Assert(FormulaEvaluator.Evaluate("=LET(x, 10, y, x*3, y+5)", ws, wb) == "35", "LET 失敗");
        Assert(FormulaEvaluator.Evaluate("=LAMBDA(a,b,a*b)(6,7)", ws, wb) == "42", "LAMBDA 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(MAP(SEQUENCE(4), LAMBDA(n, n*n)))", ws, wb) == "30", "MAP+SEQUENCE+LAMBDA 失敗");
        Assert(FormulaEvaluator.Evaluate("=REDUCE(0, C2:C5, LAMBDA(acc,v, acc+v))", ws, wb) == "169700", "REDUCE 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(SCAN(0, SEQUENCE(3), LAMBDA(a,b,a+b)))", ws, wb) == "10", "SCAN 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(BYROW(SEQUENCE(2,2,1,1), LAMBDA(r, SUM(r))))", ws, wb) == "10", "BYROW 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(BYCOL(SEQUENCE(2,2,1,1), LAMBDA(c, SUM(c))))", ws, wb) == "10", "BYCOL 失敗");
        Assert(FormulaEvaluator.Evaluate("=INDEX(MAKEARRAY(2,2,LAMBDA(r,c,r*10+c)), 2, 2)", ws, wb) == "22", "MAKEARRAY 失敗");
        Assert(FormulaEvaluator.Evaluate("=TEXTBEFORE(\"Kano-Ayu-Office\", \"-\", 2)", ws, wb) == "Kano-Ayu", "TEXTBEFORE 失敗");
        Assert(FormulaEvaluator.Evaluate("=TEXTAFTER(\"Kano-Ayu-Office\", \"-\")", ws, wb) == "Ayu-Office", "TEXTAFTER 失敗");
        Assert(FormulaEvaluator.Evaluate("=INDEX(TEXTSPLIT(\"AA,BB,CC\", \",\"), 1, 2)", ws, wb) == "BB", "TEXTSPLIT 失敗");
        Assert(FormulaEvaluator.Evaluate("=REGEXEXTRACT(\"Order #2026-99\", \"\\d+-\\d+\")", ws, wb) == "2026-99", "REGEXEXTRACT 失敗");
        Assert(FormulaEvaluator.Evaluate("=REGEXREPLACE(\"abc123def\", \"\\d+\", \"XYZ\")", ws, wb) == "abcXYZdef", "REGEXREPLACE 失敗");
        Assert(FormulaEvaluator.Evaluate("=REGEXTEST(\"abc123\", \"\\d+\")", ws, wb) == "TRUE", "REGEXTEST 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(TAKE(SORT(FILTER(C2:C5, B2:B5=\"PC\"), 1, -1), 1))", ws, wb) == "120000", "FILTER+SORT+TAKE 失敗");
        Assert(FormulaEvaluator.Evaluate("=COUNTA(DROP(UNIQUE(B2:B5), 1))", ws, wb) == "1", "UNIQUE+DROP 失敗");
        Assert(FormulaEvaluator.Evaluate("=ROWS(VSTACK(A2:A3, A4:A5))", ws, wb) == "4", "VSTACK 失敗");
        Assert(FormulaEvaluator.Evaluate("=COLUMNS(HSTACK(A2:A3, C2:C3))", ws, wb) == "2", "HSTACK 失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(GROUPBY(B2:B5, C2:C5, SUM))", ws, wb) != "", "GROUPBY 失敗");
        Assert(FormulaEvaluator.Evaluate("=ROUND(STDEV.S(10, 12, 14, 16), 3)", ws, wb) == "2.582", "STDEV.S 失敗");
        Assert(FormulaEvaluator.Evaluate("=ROUND(CORREL({1,2,3}, {2,4,6}), 4)", ws, wb) == "1", "CORREL 失敗");
        Assert(FormulaEvaluator.Evaluate("=ROUND(PMT(0.05/12, 12, -12000), 2)", ws, wb) == "1027.29", "PMT 失敗");
        Assert(FormulaEvaluator.Evaluate("=ROUND(NPV(0.1, 1000, 1000), 2)", ws, wb) == "1735.54", "NPV 失敗");
        Assert(FormulaEvaluator.Evaluate("=DEC2HEX(255)", ws, wb) == "FF", "DEC2HEX 失敗");
        Assert(FormulaEvaluator.Evaluate("=BITAND(12, 10)", ws, wb) == "8", "BITAND 失敗");
        Assert(FormulaEvaluator.Evaluate("=DATE(2026, 9, 11)", ws, wb) == "2026/09/11", "DATE 失敗");
        Assert(FormulaEvaluator.Evaluate("=DATA(2026, 9, 11)", ws, wb) == "2026/09/11", "DATA エイリアス失敗");
        Assert(FormulaEvaluator.Evaluate("=Master!B1 + 1", ws, wb) == "50001", "クロスシート参照失敗");

        ws.SetCellValue(10, 1, "", "=SEQUENCE(3, 1, 10, 10)");
        FormulaEvaluator.RecalculateSheet(ws, wb);
        Assert(ws.GetCell(10, 1).Value == "10" && ws.GetCell(11, 1).Value == "20" && ws.GetCell(12, 1).Value == "30", "動的配列スピル失敗");
        Assert(FormulaEvaluator.Evaluate("=SUM(A10#)", ws, wb) == "60", "スピル演算子 A1# 失敗");

        ws.SetCellValue(15, 2, "Obstacle");
        ws.SetCellValue(14, 2, "", "=SEQUENCE(3)");
        FormulaEvaluator.RecalculateSheet(ws, wb);
        Assert(ws.GetCell(14, 2).Value == "#SPILL!", "#SPILL! 検出失敗");

        Assert(CellFormatter.FormatValue("44866", "ggge\"年\"m\"月\"d\"日\"").StartsWith("令和4年11月1日"), "和暦フォーマット失敗");
        Assert(CellFormatter.FormatValue("1.5", "[h]:mm:ss") == "36:00:00", "累積時刻フォーマット失敗");
        Assert(CellFormatter.FormatValue("1234567", "#,##0") == "1,234,567", "3桁カンマ失敗");
        Console.WriteLine("  -> Excel 2024 全関数 / スピル / 和暦・累積書式 合格!");
        return wb;
    }

    private static string RunExcelIoTests(string tempDir)
    {
        Console.WriteLine("[3/7] Excel 互換 I/O (.xlsx, .xlsm, .xls, .wk1, .wk3, .csv) 検証...");
        var ioWb = new SpreadsheetWorkbookModel();
        var ioWs = ioWb.ActiveSheet;
        ioWs.SetCellValue(1, 1, "項目"); ioWs.SetCellValue(1, 2, "金額");
        ioWs.SetCellValue(2, 1, "ノートPC"); ioWs.SetCellValue(2, 2, "150000");
        ioWs.SetCellValue(3, 1, "合計"); ioWs.SetCellValue(3, 2, "150000", "=SUM(B2:B2)");
        ioWs.GetCell(2, 2).NumberFormat = "#,##0";
        ioWs.GetCell(1, 1).Borders.Bottom.Style = CellBorderStyleKind.Thin;
        ioWb.VbaModules.Add(new VbaModuleModel { Name = "Module1", Code = "Function CalcTax(amount)\n    CalcTax = amount * 1.1\nEnd Function" });

        string xlsxOut = Path.Combine(tempDir, "test.xlsx");
        WorkbookIO.Save(ioWb, xlsxOut);
        var loadedXlsx = WorkbookIO.Load(xlsxOut);
        Assert(loadedXlsx.ActiveSheet.GetCell(3, 2).Formula == "=SUM(B2:B2)", ".xlsx 数式往復失敗");

        string xlsmOut = Path.Combine(tempDir, "test.xlsm");
        WorkbookIO.Save(ioWb, xlsmOut);
        var loadedXlsm = WorkbookIO.Load(xlsmOut);
        Assert(loadedXlsm.VbaModules.Count > 0, ".xlsm VBAモジュール保持失敗");

        string xlsOut = Path.Combine(tempDir, "test.xls");
        WorkbookIO.Save(ioWb, xlsOut);
        var loadedXls = WorkbookIO.Load(xlsOut);
        Assert(loadedXls.ActiveSheet.GetCell(2, 1).Value == "ノートPC", ".xls BIFF8 往復失敗");

        string wk1Out = Path.Combine(tempDir, "test.wk1");
        WorkbookIO.Save(ioWb, wk1Out);
        var loadedWk1 = WorkbookIO.Load(wk1Out);
        Assert(loadedWk1.ActiveSheet.GetCell(2, 1).Value == "ノートPC" && loadedWk1.ActiveSheet.GetCell(2, 2).Value == "150000", ".wk1 Lotus往復失敗");

        string wk3Out = Path.Combine(tempDir, "test.wk3");
        using (var wkMs = new MemoryStream())
        using (var wbw = new BinaryWriter(wkMs))
        {
            void WriteWkRec(ushort op, byte[] payload) { wbw.Write(op); wbw.Write((ushort)payload.Length); wbw.Write(payload); }
            WriteWkRec(0x0000, new byte[] { 0x00, 0x10, 0x04, 0x10 });

            byte[] cp932Text = EncodingInit.GetCp932().GetBytes("ロータス日本語");
            var lmbcsBytes = new List<byte> { 0, 0, 0, 0, (byte)'\'' };
            for (int i = 0; i < cp932Text.Length;)
            {
                if (cp932Text[i] >= 0x80 && i + 1 < cp932Text.Length)
                {
                    lmbcsBytes.Add(0x10);
                    lmbcsBytes.Add(cp932Text[i]);
                    lmbcsBytes.Add(cp932Text[i + 1]);
                    i += 2;
                }
                else
                {
                    lmbcsBytes.Add(cp932Text[i++]);
                }
            }
            lmbcsBytes.Add(0);
            WriteWkRec(0x0016, lmbcsBytes.ToArray());

            byte[] numPayload = new byte[14];
            numPayload[3] = 1;
            BitConverter.GetBytes(0xAA000000_00000000UL).CopyTo(numPayload, 4);
            BitConverter.GetBytes((ushort)0x4004).CopyTo(numPayload, 12);
            WriteWkRec(0x0017, numPayload);

            WriteWkRec(0x0001, Array.Empty<byte>());
            File.WriteAllBytes(wk3Out, wkMs.ToArray());
        }
        var loadedWk3 = WorkbookIO.Load(wk3Out);
        Assert(loadedWk3.ActiveSheet.GetCell(1, 1).Value.Contains("ロータス日本語"), ".wk3 LMBCS日本語読み込み失敗");
        Assert(loadedWk3.ActiveSheet.GetCell(1, 2).Value == "42.5", ".wk3 80-bit浮動小数点読み込み失敗");

        string csvOut = Path.Combine(tempDir, "test.csv");
        WorkbookIO.Save(ioWb, csvOut);
        var loadedCsv = WorkbookIO.Load(csvOut);
        Assert(loadedCsv.ActiveSheet.GetCell(2, 1).Value == "ノートPC", ".csv 往復失敗");
        Console.WriteLine("  -> Excel全形式 (.xlsx/.xlsm/.xls/.wk1/.wk3/.csv) 合格!");
        return xlsxOut;
    }

    private static string RunPowerPointTests(string tempDir)
    {
        Console.WriteLine("[4/7] PowerPoint 互換 I/O (.pptx, .pptm, .potx, .ppt) 検証...");
        var pres = new PresentationModel { Title = "プレゼン検証", ThemeKind = SlideThemeKind.OceanBlue };
        var s2 = new SlideModel { Title = "スライド2", Notes = "発表者メモテスト", Transition = SlideTransitionKind.Fade };
        s2.Shapes.Add(new SlideShapeModel { ShapeKind = ShapeKind.Star5, Text = "星図形", Left = 100, Top = 100, Width = 200, Height = 200, FillColorHex = "0F6CBD" });
        pres.Slides.Add(s2);
        pres.VbaModules.Add(new VbaModuleModel { Name = "Module1", Code = "Sub SlideMacro()\n    Slides.Add\nEnd Sub" });

        foreach (string ext in new[] { ".pptx", ".pptm", ".potx", ".ppt" })
        {
            string path = Path.Combine(tempDir, "test" + ext);
            PresentationIO.Save(pres, path);
            var loaded = PresentationIO.Load(path);
            Assert(loaded.Slides.Count >= 2, $"{ext} スライド数検証失敗 (count={loaded.Slides.Count})");
        }
        Console.WriteLine("  -> PowerPoint全形式 (.pptx/.pptm/.potx/.ppt) 合格!");
        return Path.Combine(tempDir, "test.pptx");
    }

    private static void RunVbaTests()
    {
        Console.WriteLine("[5/7] 高互換VBAエンジン & MS-OVBA圧縮/展開 検証...");
        var vbaWb = new SpreadsheetWorkbookModel();
        var vbaWs = vbaWb.ActiveSheet;
        for (int i = 1; i <= 5; i++) vbaWs.SetCellValue(i, 1, (i * 10).ToString());

        string advancedVba = @"
Option Explicit

Sub ComplexMacro()
    Dim arr() As Double
    ReDim arr(1 To 2)
    arr(1) = 100
    arr(2) = 200
    ReDim Preserve arr(1 To 3)
    arr(3) = 300

    Dim total As Double
    Dim cell As Object
    total = 0
    For Each cell In Range(""A1:A5"")
        total = total + cell.Value
    Next cell

    With Range(""B1"")
        .Value = total + arr(1) + arr(3)
        .Font.Bold = True
        .Font.Color = RGB(255, 0, 0)
        .Interior.Color = RGB(255, 255, 0)
    End With

    Dim dict As Object
    Set dict = CreateObject(""Scripting.Dictionary"")
    dict.Add ""Sum"", WorksheetFunction.Sum(Range(""A1:A5""))
    dict(""Bonus"") = 50
    Range(""B2"").Value = dict(""Sum"") + dict(""Bonus"")

    Dim score As Integer
    score = 85
    Select Case score
        Case 0 To 59
            Range(""B3"").Value = ""C""
        Case 60 To 79
            Range(""B3"").Value = ""B""
        Case Is >= 80
            Range(""B3"").Value = ""A""
        Case Else
            Range(""B3"").Value = ""F""
    End Select

    On Error Resume Next
    Err.Raise 1001, ""Test"", ""SampleError""
    Range(""B4"").Value = Err.Number
    Err.Clear
    On Error GoTo 0
End Sub

Function CalcTax(ByVal amount As Double) As Double
    CalcTax = amount * 1.1
End Function
";
        var logs = new List<string>();
        VbaEditorService.ExecuteMacro(advancedVba, "ComplexMacro", vbaWb, s => logs.Add(s));
        Assert(vbaWs.GetCell(1, 2).Value == "550", $"VBA With/ForEach/ReDim失敗 (B1={vbaWs.GetCell(1, 2).Value})");
        Assert(vbaWs.GetCell(1, 2).IsBold && vbaWs.GetCell(1, 2).TextColorHex == "FF0000", "VBA Font書式設定失敗");
        Assert(vbaWs.GetCell(2, 2).Value == "200", $"VBA Dictionary/WorksheetFunction失敗 (B2={vbaWs.GetCell(2, 2).Value})");
        Assert(vbaWs.GetCell(3, 2).Value == "A", $"VBA Select Case Is/To失敗 (B3={vbaWs.GetCell(3, 2).Value})");
        Assert(vbaWs.GetCell(4, 2).Value == "1001", $"VBA On Error Resume Next 失敗 (B4={vbaWs.GetCell(4, 2).Value})");

        vbaWb.VbaModules.Add(new VbaModuleModel { Name = "ModUdf", Code = advancedVba });
        vbaWs.SetCellValue(6, 2, "", "=CalcTax(1000)");
        FormulaEvaluator.RecalculateSheet(vbaWs, vbaWb);
        Assert(vbaWs.GetCell(6, 2).Value == "1100", $"Excel数式内VBA UDF呼び出し失敗 (B6={vbaWs.GetCell(6, 2).Value})");

        var vbaDoc = new WordDocumentModel();
        VbaEditorService.ExecuteWordMacro(
            new[] { new VbaModuleModel { Name = "ModWord", Code = "Sub WMacro()\n    ActiveDocument.Paragraphs.Add \"WordMacroOK\"\nEnd Sub" } },
            "WMacro",
            vbaDoc);
        Assert(vbaDoc.Paragraphs.Any(p => p.FullText == "WordMacroOK"), "Word VBAマクロ実行失敗");

        var vbaPres = new PresentationModel();
        int beforeSlides = vbaPres.Slides.Count;
        VbaEditorService.ExecuteSlideMacro(
            new[] { new VbaModuleModel { Name = "ModSlide", Code = "Sub PMacro()\n    Slides.Add\nEnd Sub" } },
            "PMacro",
            vbaPres);
        Assert(vbaPres.Slides.Count == beforeSlides + 1, "PowerPoint VBAマクロ実行失敗");

        byte[] rawVbaSample = Encoding.UTF8.GetBytes("Sub Hello()\r\n    MsgBox \"MS-OVBA RoundTrip OK!\"\r\nEnd Sub\r\n");
        byte[] compressed = VbaProjectBinaryCodec.Compress(rawVbaSample);
        byte[] decompressed = VbaProjectBinaryCodec.Decompress(compressed);
        Assert(rawVbaSample.SequenceEqual(decompressed), "MS-OVBA LZ77 圧縮・展開往復失敗");
        Console.WriteLine("  -> VBA高互換エンジン / UDF / Word・PPT OM / MS-OVBA LZ77 合格!");
    }

    private static void RunRealFileTests(string tempDir)
    {
        Console.WriteLine("[6/9] 実ファイル互換検証 (任意ローカルディレクトリ)...");
        string? dir = Environment.GetEnvironmentVariable("KANOAYU_REAL_XLSX_DIR");
        if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir))
        {
            Console.WriteLine("  -> 環境変数 KANOAYU_REAL_XLSX_DIR 未設定のためスキップ (任意ローカル検証)");
            return;
        }

        string[] testFiles = Directory.GetFiles(dir, "*.xlsx");
        if (testFiles.Length == 0)
        {
            Console.WriteLine("  -> 対象ディレクトリに .xlsx が存在しないためスキップ");
            return;
        }

        int checkedCount = 0;
        foreach (string targetPath in testFiles.Take(3))
        {
            var realWb = WorkbookIO.Load(targetPath);
            var realWs = realWb.ActiveSheet;
            Assert(realWb.Worksheets.Count >= 1, $"シート数が0です: {Path.GetFileName(targetPath)}");

            string rtPath = Path.Combine(tempDir, $"real_roundtrip_{checkedCount}.xlsx");
            WorkbookIO.Save(realWb, rtPath);
            var reloaded = WorkbookIO.Load(rtPath).ActiveSheet;
            Assert(reloaded.Shapes.Count == realWs.Shapes.Count, "往復保存で図形数が不一致です");
            Assert(reloaded.HiddenColumns.Count == realWs.HiddenColumns.Count, "往復保存で非表示列数が不一致です");
            checkedCount++;
        }

        Console.WriteLine($"  -> 実ファイル汎用検証 {checkedCount} 件合格!");
    }

    private static void RunV61ExcelFeatureTests(string tempDir)
    {
        Console.WriteLine("[7/9] Excel v6.1 拡張機能検証 (非表示行列・DrawingML図形・表示モード往復)...");
        var wb = new SpreadsheetWorkbookModel();
        var ws = wb.ActiveSheet;
        ws.Name = "FeatureSheet";
        ws.HiddenColumns.Add(3);
        ws.HiddenRows.Add(4);
        ws.SheetViewMode = "pageBreakPreview";
        ws.ZoomScalePercent = 85;
        ws.SetCellValue(2, 2, "B2横はみ出し確認用の非常に長いテキスト文字列です");
        ws.Shapes.Add(new SpreadsheetShapeModel
        {
            Text = "毎月、月末までに提出してください。",
            FromCol = 5,
            FromRow = 5,
            ToCol = 10,
            ToRow = 7,
            HasFill = true,
            FillColorHex = "FFFFFF",
            HasOutline = true,
            OutlineColorHex = "000000",
            OutlineWidthPt = 1.0
        });

        string path = Path.Combine(tempDir, "v61_excel_features.xlsx");
        WorkbookIO.Save(wb, path);
        var loaded = WorkbookIO.Load(path).ActiveSheet;

        Assert(loaded.HiddenColumns.Contains(3), "HiddenColumns 往復保存失敗");
        Assert(loaded.HiddenRows.Contains(4), "HiddenRows 往復保存失敗");
        Assert(loaded.Shapes.Count == 1 && loaded.Shapes[0].Text.Contains("毎月"), "DrawingML Shapes 往復保存失敗");
        Assert(loaded.SheetViewMode == "pageBreakPreview" && loaded.ZoomScalePercent == 85, "SheetViewMode/ZoomScale 往復保存失敗");
        Console.WriteLine("  -> Excel v6.1 拡張機能検証 合格!");
    }

    private static void RunWordPressAndAddinTests(string tempDir)
    {
        Console.WriteLine("[8/9] 内蔵WordPressコピー & MS Officeアドイン互換検証...");

        // 1. WordPressCopyService
        var doc = new WordDocumentModel();
        var h1 = new WordParagraphModel { HeadingLevel = HeadingLevelKind.Heading1 };
        h1.Runs.Add(new WordRunModel { Text = "記事タイトル" });
        doc.Blocks.Add(h1);

        var body = new WordParagraphModel();
        body.Runs.Add(new WordRunModel { Text = "重要", IsBold = true });
        body.Runs.Add(new WordRunModel { Text = "ポイント", IsItalic = true });
        body.Runs.Add(new WordRunModel { InlineImage = new WordImageModel { WidthEmu = 914400, HeightEmu = 914400, ContentType = "image/png" } });
        doc.Blocks.Add(body);

        var bullet = new WordParagraphModel { IsBullet = true };
        bullet.Runs.Add(new WordRunModel { Text = "箇条書き項目" });
        doc.Blocks.Add(bullet);

        var tbl = new WordTableModel { RowCount = 1, ColumnCount = 1 };
        var cell = new WordTableCellModel();
        var cp = new WordParagraphModel();
        cp.Runs.Add(new WordRunModel { Text = "セルA" });
        cell.Paragraphs.Add(cp);
        tbl.Rows.Add(new List<WordTableCellModel> { cell });
        doc.Blocks.Add(tbl);

        WordPressCopyResult cleanRes = WordPressCopyService.ConvertDocument(doc, new WordPressCopyOptions { ShiftHeadingsToH2 = true, Format = WordPressOutputFormat.CleanHtml });
        Assert(cleanRes.HtmlContent != null && cleanRes.HtmlContent.Contains("<h2>記事タイトル</h2>"), "WP H1->H2変換失敗");
        Assert(cleanRes.HtmlContent!.Contains("<strong>重要</strong>") && cleanRes.HtmlContent.Contains("<em>ポイント</em>"), "WP装飾変換失敗");
        Assert(cleanRes.HtmlContent.Contains("<ul>") && cleanRes.HtmlContent.Contains("<table>"), "WPリスト/表変換失敗");
        Assert(cleanRes.HtmlContent.Contains("画像1"), "WP画像プレースホルダー変換失敗");

        string cfHtml = WordPressCopyService.BuildWindowsCfHtml(cleanRes.HtmlContent);
        Assert(cfHtml.Contains("Version:0.9") && cfHtml.Contains("StartHTML:") && cfHtml.Contains("<!--StartFragment-->"), "CF_HTML形式生成失敗");

        WordPressCopyResult mdRes = WordPressCopyService.ConvertDocument(doc, new WordPressCopyOptions { ShiftHeadingsToH2 = true, Format = WordPressOutputFormat.Markdown });
        Assert(mdRes.PlainContent.Contains("## 記事タイトル") && mdRes.PlainContent.Contains("**重要**"), "WP Markdown変換失敗");

        // 2. OfficeManifestParser (external + temp synthetic manifest)
        string realWpManifest = @"D:\Org_Apps\KanoAyuWordPressCopy\src\manifest.xml";
        if (File.Exists(realWpManifest))
        {
            OfficeAddinEntry parsedReal = OfficeManifestParser.Parse(realWpManifest);
            Assert(parsedReal.Kind == OfficeAddinKind.WebManifest && parsedReal.Commands.Count >= 2,
                $"WordPressCopy manifest解析失敗: Commands={parsedReal.Commands.Count}");
            Assert(parsedReal.SupportedHosts.Contains(OfficeHostKind.Word), "WordPressCopy Host=Word 判定失敗");
        }

        string tempManifestPath = Path.Combine(tempDir, "sample_addin_manifest.xml");
        File.WriteAllText(tempManifestPath, """
            <?xml version="1.0" encoding="UTF-8"?>
            <OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
                       xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
                       xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
                       xsi:type="TaskPaneApp">
              <Id>11111111-2222-3333-4444-555555555555</Id>
              <Version>1.2.3.4</Version>
              <ProviderName>KanoAyuLab</ProviderName>
              <DefaultLocale>ja-JP</DefaultLocale>
              <DisplayName DefaultValue="テストアドイン"/>
              <Description DefaultValue="WebAddin互換テスト"/>
              <Hosts><Host Name="Document"/><Host Name="Workbook"/></Hosts>
              <DefaultSettings><SourceLocation DefaultValue="https://localhost:3000/taskpane.html"/></DefaultSettings>
              <ov:VersionOverrides xsi:type="VersionOverridesV1_0">
                <ov:Hosts>
                  <ov:Host xsi:type="Document">
                    <ov:DesktopFormFactor>
                      <ov:FunctionFile resid="Func.Url"/>
                      <ov:ExtensionPoint xsi:type="PrimaryCommandSurface">
                        <ov:OfficeTab id="TabHome">
                          <ov:Group id="Grp1">
                            <ov:Control xsi:type="Button" id="BtnFunc">
                              <ov:Label resid="Lbl.Func"/>
                              <ov:Action xsi:type="ExecuteFunction"><ov:FunctionName>runAction</ov:FunctionName></ov:Action>
                            </ov:Control>
                            <ov:Control xsi:type="Button" id="BtnPane">
                              <ov:Label resid="Lbl.Pane"/>
                              <ov:Action xsi:type="ShowTaskpane"><ov:SourceLocation resid="Pane.Url"/></ov:Action>
                            </ov:Control>
                          </ov:Group>
                        </ov:OfficeTab>
                      </ov:ExtensionPoint>
                    </ov:DesktopFormFactor>
                  </ov:Host>
                </ov:Hosts>
                <ov:Resources>
                  <bt:Urls xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0">
                    <bt:Url id="Func.Url" DefaultValue="https://localhost:3000/commands.html"/>
                    <bt:Url id="Pane.Url" DefaultValue="https://localhost:3000/taskpane.html"/>
                  </bt:Urls>
                  <bt:ShortStrings xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0">
                    <bt:String id="Lbl.Func" DefaultValue="即実行"/>
                    <bt:String id="Lbl.Pane" DefaultValue="パネル"/>
                  </bt:ShortStrings>
                </ov:Resources>
              </ov:VersionOverrides>
            </OfficeApp>
            """, Encoding.UTF8);

        OfficeAddinEntry synManifest = OfficeManifestParser.Parse(tempManifestPath);
        Assert(synManifest.Name == "テストアドイン" && synManifest.Commands.Count == 2,
            $"合成Manifest解析エラー: {synManifest.Name}, cmds={synManifest.Commands.Count}");
        Assert(synManifest.Commands.Any(c => c.ActionKind == OfficeCommandActionKind.ExecuteFunction && c.FunctionName == "runAction"),
            "ExecuteFunctionコマンド解析失敗");
        Assert(synManifest.Commands.Any(c => c.ActionKind == OfficeCommandActionKind.ShowTaskpane),
            "ShowTaskpaneコマンド解析失敗");

        // 3. Bridge RPC tests
        var wordBridge = new WordAddinBridge(() => doc, () => 0, () => { });
        wordBridge.HandleRpcAsync("word.insertText", JsonDocument.Parse("{\"text\":\"RpcAdded\"}").RootElement).GetAwaiter().GetResult();
        object? wData = wordBridge.HandleRpcAsync("word.getDocumentData", JsonDocument.Parse("{\"scope\":\"document\"}").RootElement).GetAwaiter().GetResult();
        Assert(JsonSerializer.Serialize(wData).Contains("RpcAdded"), "WordAddinBridge RPC 失敗");

        var excelWb = new SpreadsheetWorkbookModel();
        var excelBridge = new ExcelAddinBridge(() => excelWb, () => (1, 1, 1, 2), () => { });
        excelBridge.HandleRpcAsync("excel.setRange", JsonDocument.Parse("{\"values\":[[\"10\",\"=A1*2\"]]}").RootElement).GetAwaiter().GetResult();
        object? eData = excelBridge.HandleRpcAsync("excel.getRange", JsonDocument.Parse("{}").RootElement).GetAwaiter().GetResult();
        Assert(JsonSerializer.Serialize(eData).Contains("20"), "ExcelAddinBridge RPC 失敗");

        var pres = new PresentationModel();
        var slideBridge = new SlideAddinBridge(() => pres, () => 0, () => { });
        slideBridge.HandleRpcAsync("ppt.addSlide", JsonDocument.Parse("{\"title\":\"AddedSlide\"}").RootElement).GetAwaiter().GetResult();
        object? pData = slideBridge.HandleRpcAsync("ppt.getSlides", JsonDocument.Parse("{}").RootElement).GetAwaiter().GetResult();
        Assert(JsonSerializer.Serialize(pData).Contains("AddedSlide"), "SlideAddinBridge RPC 失敗");

        // 4. .xlam VBA UDF Add-in integration test (preserving user's addins.json)
        bool hadAddinReg = File.Exists(OfficeAddinManager.RegistryFilePath);
        string? origAddinReg = hadAddinReg ? File.ReadAllText(OfficeAddinManager.RegistryFilePath) : null;
        try
        {
            var addonWb = new SpreadsheetWorkbookModel();
            addonWb.VbaModules.Add(new VbaModuleModel
            {
                Name = "AddonMod",
                Code = "Function AddonTax(x As Double) As Double\r\n    AddonTax = x * 1.2\r\nEnd Function\r\n"
            });
            string tmpXlsm = Path.Combine(tempDir, "tax_addon.xlsm");
            string tmpXlam = Path.Combine(tempDir, "tax_addon.xlam");
            WorkbookIO.Save(addonWb, tmpXlsm);
            File.Copy(tmpXlsm, tmpXlam, true);

            OfficeAddinEntry installed = OfficeAddinManager.InstallFromFile(tmpXlam);
            try
            {
                var targetWb = new SpreadsheetWorkbookModel();
                targetWb.ActiveSheet.SetCellValue(1, 1, string.Empty, "=AddonTax(500)");
                FormulaEvaluator.RecalculateSheet(targetWb.ActiveSheet, targetWb);
                Assert(targetWb.ActiveSheet.GetCell(1, 1).Value == "600",
                    $".xlam UDF評価失敗: A1='{targetWb.ActiveSheet.GetCell(1, 1).Value}'");
            }
            finally
            {
                OfficeAddinManager.Remove(installed.Id);
            }
        }
        finally
        {
            if (hadAddinReg && origAddinReg != null)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(OfficeAddinManager.RegistryFilePath)!);
                File.WriteAllText(OfficeAddinManager.RegistryFilePath, origAddinReg);
            }
            else if (!hadAddinReg && File.Exists(OfficeAddinManager.RegistryFilePath))
            {
                try { File.Delete(OfficeAddinManager.RegistryFilePath); } catch { }
            }
        }

        Console.WriteLine("  -> 内蔵WPコピー / Manifest解析 / Bridge RPC / .xlam UDF 検証すべて合格!");

        // 5. ProofreadingService (Word簡易文章校正)
        var pfDoc = new WordDocumentModel();
        var pfP1 = new WordParagraphModel();
        pfP1.Runs.Add(new WordRunModel { Text = "重要箇所", IsBold = true });
        pfP1.Runs.Add(new WordRunModel { Text = "はまず最初に画面が見れるか、以外と多いシュミレーションを確認しました。。" });
        pfDoc.Blocks.Add(pfP1);

        var pfP2 = new WordParagraphModel();
        pfP2.Runs.Add(new WordRunModel { Text = "東京がが晴れており、Ｗｏｒｄでは recieve the the 「未閉じ" });
        pfDoc.Blocks.Add(pfP2);

        var pfP3 = new WordParagraphModel();
        pfP3.Runs.Add(new WordRunModel
        {
            Text = "これはテスト用の文章です。次も確認します。一方では結果が明確である。さらに別の観点も重要だった。" +
                   "長く続く表現の例として、仕様書や設計書などの技術文書を一気に読み通す際に読点の数が極端に少なく長大な一文になっていると読者が構造や意味を正確に把握しにくくなるため適度に句点で区切って見通しを良くすることが非常に大切である。"
        });
        pfDoc.Blocks.Add(pfP3);

        ProofreadReportModel rpt = ProofreadingService.Analyze(pfDoc);
        foreach (ProofreadRuleKind rk in new[]
        {
            ProofreadRuleKind.RedundantExpr,
            ProofreadRuleKind.RaNuki,
            ProofreadRuleKind.TypoAndKanji,
            ProofreadRuleKind.DuplicateWord,
            ProofreadRuleKind.SpacingAndWidth,
            ProofreadRuleKind.EnglishTypo,
            ProofreadRuleKind.BracketMismatch,
            ProofreadRuleKind.LongSentence,
            ProofreadRuleKind.StyleMix
        })
        {
            Assert(rpt.Issues.Any(i => i.RuleKind == rk), $"ProofreadingService ルール未検出: {rk}");
        }

        int fixedCount = ProofreadingService.ApplyAllFixes(pfDoc);
        Assert(fixedCount >= 9, $"ProofreadingService 一括修正件数不足: {fixedCount}");
        Assert(pfP1.Runs[0].IsBold && pfP1.Runs[0].Text == "重要箇所", "ProofreadingService 太字Run保護失敗");
        Assert(pfP1.FullText == "重要箇所は最初に画面が見られるか、意外と多いシミュレーションを確認しました。",
            $"段落1自動修正結果不一致: {pfP1.FullText}");
        Assert(pfP2.FullText == "東京が晴れており、Wordでは receive the 「未閉じ",
            $"段落2自動修正結果不一致: {pfP2.FullText}");

        ProofreadReportModel afterRpt = ProofreadingService.Analyze(pfDoc);
        Assert(afterRpt.Issues.Count(i => i.CanAutoFix) == 0,
            $"一括修正後の自動修正対象残存: {afterRpt.Issues.Count(i => i.CanAutoFix)}");
        Console.WriteLine("  -> Word 簡易文章校正 (検出・書式維持単体/一括自動修正) 検証合格!");
    }

    private static void RunWpfUiTests(string docxPath, string xlsxPath, string pptxPath, SpreadsheetWorkbookModel sampleWb)
    {
        Console.WriteLine("[9/9] WPF UI & 全アプリ起動検証 (STA)...");

        bool hadSettingsFile = File.Exists(RecentFilesService.SettingsFilePath);
        string? originalSettingsJson = hadSettingsFile ? File.ReadAllText(RecentFilesService.SettingsFilePath) : null;

        try
        {
            var app = Application.Current ?? new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };

            var styleUri = new Uri("pack://application:,,,/KanoAyuOffice.UI;component/Themes/OfficeFluentStyles.xaml", UriKind.Absolute);
            app.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = styleUri });

            var wordWs = new WordWorkspaceControl();
            Assert(!wordWs.IsModified, "WordWorkspaceControl 初期状態で IsModified が true");
            var wordZoom = wordWs.FindName("ZoomSlider") as Slider;
            var wordTx = wordWs.FindName("ZoomTransform") as ScaleTransform;
            Assert(wordZoom != null && wordTx != null, "Word ズームUI要素未検出");
            wordZoom!.Value = 1.25;
            Assert(Math.Abs(wordTx!.ScaleX - 1.25) < 0.01, "Word ズーム反映失敗");
            Assert(wordWs.LoadFile(docxPath) && !wordWs.IsModified, "WordWorkspaceControl LoadFile失敗");
            wordWs.SetViewMode(WordViewModeKind.WebLayout);
            Assert(wordWs.ViewMode == WordViewModeKind.WebLayout, "Word WebLayout切替失敗");
            var pagesHost = wordWs.FindName("PagesHost") as StackPanel;
            Assert(pagesHost != null && pagesHost.Children.OfType<DocumentPageCanvas>().First().HidePageChrome, "Word WebLayout Chrome非表示失敗");
            wordWs.SetViewMode(WordViewModeKind.ReadMode);
            Assert(pagesHost!.Children.OfType<DocumentPageCanvas>().First().WarmPaperBackground, "Word ReadMode 用紙色失敗");
            wordWs.SetViewMode(WordViewModeKind.Draft);
            wordWs.SetViewMode(WordViewModeKind.PrintLayout);
            Assert(wordWs.ViewMode == WordViewModeKind.PrintLayout, "Word PrintLayout復帰失敗");

            var excelWs = new ExcelWorkspaceControl();
            Assert(!excelWs.IsModified, "ExcelWorkspaceControl 初期状態で IsModified が true");
            var excelZoom = excelWs.FindName("ZoomSlider") as Slider;
            Assert(excelZoom != null, "Excel ズームUI要素未検出");
            excelZoom!.Value = 1.25;
            Assert(excelWs.LoadFile(xlsxPath) && !excelWs.IsModified, "ExcelWorkspaceControl LoadFile失敗");
            excelWs.SetViewMode(ExcelViewModeKind.PageLayout);
            Assert(excelWs.ViewMode == ExcelViewModeKind.PageLayout, "Excel PageLayout切替失敗");
            excelWs.SetViewMode(ExcelViewModeKind.PageBreakPreview);
            Assert(excelWs.ViewMode == ExcelViewModeKind.PageBreakPreview, "Excel PageBreakPreview切替失敗");
            excelWs.SetViewMode(ExcelViewModeKind.Normal);
            Assert(excelWs.ViewMode == ExcelViewModeKind.Normal, "Excel Normal復帰失敗");

            string? verifyXlsx = Environment.GetEnvironmentVariable("KANOAYU_VERIFY_XLSX");
            if (!string.IsNullOrWhiteSpace(verifyXlsx) && File.Exists(verifyXlsx))
            {
                string renderOutDir = Path.Combine(Path.GetTempPath(), "KanoAyuOffice_v62_Renders");
                Directory.CreateDirectory(renderOutDir);
                var verifyWb = WorkbookIO.Load(verifyXlsx);
                var renderGrid = new SpreadsheetGridControl { Width = 1280, Height = 720 };
                renderGrid.Bind(verifyWb, verifyWb.ActiveSheet);
                renderGrid.ViewMode = ExcelViewModeKind.PageBreakPreview;
                renderGrid.ZoomScale = Math.Clamp(verifyWb.ActiveSheet.ZoomScalePercent / 100.0, 0.5, 2.0);
                var hostBorder = new Border { Width = 1280, Height = 720, Background = Brushes.White, Child = renderGrid };
                hostBorder.Measure(new Size(1280, 720));
                hostBorder.Arrange(new Rect(0, 0, 1280, 720));
                hostBorder.UpdateLayout();

                SaveVisualPng(hostBorder, Path.Combine(renderOutDir, "excel_verify_top.png"), 1280, 720);
                renderGrid.NavigateTo(55, 1);
                hostBorder.UpdateLayout();
                SaveVisualPng(hostBorder, Path.Combine(renderOutDir, "excel_verify_bottom.png"), 1280, 720);
            }

            var slideWs = new SlideWorkspaceControl();
            Assert(!slideWs.IsModified, "SlideWorkspaceControl 初期状態で IsModified が true");
            Assert(slideWs.LoadFile(pptxPath) && !slideWs.IsModified, "SlideWorkspaceControl LoadFile失敗");
            var slideZoom = slideWs.FindName("ZoomSlider") as Slider;
            Assert(slideZoom != null, "Slide ズームUI要素未検出");
            slideZoom!.Value = 1.25;
            slideWs.SetViewMode(SlideViewModeKind.SlideSorter);
            Assert(slideWs.ViewMode == SlideViewModeKind.SlideSorter, "PowerPoint SlideSorter切替失敗");
            slideWs.SetViewMode(SlideViewModeKind.NotesPage);
            slideWs.SetViewMode(SlideViewModeKind.ReadingView);
            slideWs.SetViewMode(SlideViewModeKind.Normal);
            Assert(slideWs.ViewMode == SlideViewModeKind.Normal, "PowerPoint Normal復帰失敗");

            var writerWin = new KanoAyuOffice.Writer.MainWindow();
            var calcWin = new KanoAyuOffice.Calc.MainWindow();
            var slideWin = new KanoAyuOffice.Slide.MainWindow();
            var appWin = new KanoAyuOffice.App.MainWindow();

            Rect workArea = SystemParameters.WorkArea;
            foreach (Window win in new Window[] { writerWin, calcWin, slideWin, appWin })
            {
                Assert(win.Width <= workArea.Width && win.Height <= workArea.Height,
                    $"ウィンドウサイズが WorkArea を超過: {win.GetType().FullName} ({win.Width}x{win.Height} > {workArea.Width}x{workArea.Height})");
                Assert(win.Top >= workArea.Top && win.Left >= workArea.Left,
                    $"ウィンドウ初期座標が WorkArea 外: {win.GetType().FullName} ({win.Left},{win.Top})");
                Assert(win.ResizeMode == ResizeMode.CanResize, $"最大化不可状態: {win.GetType().FullName}");
            }

            var waDoc = new WordDocumentModel();
            foreach (WordArtPresetKind preset in Enum.GetValues<WordArtPresetKind>())
            {
                var wa = new WordWordArtModel { Text = $"Art-{preset}", Preset = preset, FontFamily = "Meiryo UI", FontSizePt = 28 };
                waDoc.WordArts.Add(wa);
                waDoc.Blocks.Add(wa);
            }
            Assert(waDoc.WordArts.Count == 12, $"WordArt プリセット数不一致: {waDoc.WordArts.Count}");

            string waDocxPath = Path.Combine(Path.GetDirectoryName(docxPath)!, "wordart12.docx");
            WordDocumentIO.Save(waDoc, waDocxPath);
            var loadedWaDoc = WordDocumentIO.Load(waDocxPath);
            Assert(loadedWaDoc.WordArts.Count == 12 && loadedWaDoc.WordArts[11].Preset == WordArtPresetKind.OceanWave,
                "12種 WordArt .docx 往復保存/読込失敗");
            Assert(LayoutEngine.CalculateLayout(loadedWaDoc).Pages.SelectMany(p => p.Blocks).OfType<WordArtLayout>().Count() == 12,
                "12種 WordArt LayoutEngine 配置失敗");

            appWin.OpenFileInNewTab(docxPath);
            appWin.OpenFileInNewTab(xlsxPath);
            appWin.OpenFileInNewTab(pptxPath);

            MethodInfo? openNewTab = typeof(KanoAyuOffice.App.MainWindow).GetMethod("OpenNewWorkspaceTab", BindingFlags.Instance | BindingFlags.NonPublic);
            Assert(openNewTab != null, "OpenNewWorkspaceTab メソッド未検出");
            openNewTab!.Invoke(appWin, new object[] { DocumentKind.WordDocument });
            openNewTab.Invoke(appWin, new object[] { DocumentKind.ExcelWorkbook });
            openNewTab.Invoke(appWin, new object[] { DocumentKind.PowerPointPresentation });

            // RecentFilesService Add / Remove / Clear 検証
            RecentFilesService.ClearRecent();
            Assert(RecentFilesService.Load().RecentFiles.Count == 0, "RecentFilesService ClearRecent 失敗");
            RecentFilesService.AddRecent(docxPath, DocumentKind.WordDocument);
            RecentFilesService.AddRecent(xlsxPath, DocumentKind.ExcelWorkbook);
            Assert(RecentFilesService.Load().RecentFiles.Count == 2, "RecentFilesService AddRecent 失敗");
            RecentFilesService.RemoveRecent(docxPath);
            Assert(RecentFilesService.Load().RecentFiles.Count == 1 && RecentFilesService.Load().RecentFiles[0].FilePath == xlsxPath,
                "RecentFilesService RemoveRecent 失敗");

            var backstage = new BackstageView();
            backstage.RefreshRecentList();
            RecentFilesService.ClearRecent();
            Assert(RecentFilesService.Load().RecentFiles.Count == 0, "RecentFilesService 全消去後件数エラー");

            var vbaWin = new VbaIdeWindow(new List<VbaModuleModel>(), workbook: sampleWb);
            var fnDlg = new InsertFunctionDialog();
            var findDlg = new FindReplaceDialog();
            var waDlg = new WordArtDialog("KanoAyuWordArt");
            Assert(waDlg.Width <= workArea.Width && waDlg.Height <= workArea.Height, "WordArtDialog WorkArea 超過");

            var wpPane = new WordPressCopyPane();
            wpPane.BindDocumentProvider(() => (new WordDocumentModel(), 0));
            var prPane = new ProofreadPane();
            prPane.BindDocumentProvider(() => new WordDocumentModel());
            Assert(wordWs.FindName("ProofreadPane") is ProofreadPane, "WordWorkspaceControl ProofreadPane未接続");
            var hostPane = new OfficeAddinHostPane();
            var addinDlg = new AddinManagerDialog(OfficeHostKind.Word);
            Assert(addinDlg.Width <= workArea.Width && addinDlg.Height <= workArea.Height, "AddinManagerDialog WorkArea 超過");

            var pwdDlg = new PasswordDialog(PasswordDialogMode.ConfigureProtection, "Test.docx");
            var histDlg = new VersionHistoryDialog(docxPath, DocumentKind.WordDocument, "段落 2", "sample");
            var assocDlg = new FileAssociationDialog();
            Assert(assocDlg.Width <= workArea.Width && assocDlg.Height <= workArea.Height, "FileAssociationDialog WorkArea 超過");

            RenderV62VisualChecks();

            assocDlg.Close();
            histDlg.Close();
            pwdDlg.Close();
            addinDlg.Close();
            waDlg.Close();
            vbaWin.Close();
            fnDlg.Close();
            findDlg.Close();
            writerWin.Close();
            calcWin.Close();
            slideWin.Close();
            appWin.Close();

            Dispatcher.CurrentDispatcher.InvokeShutdown();
            Console.WriteLine("  -> WPF全ワークスペース / 全ウィンドウ / Suiteタブ / 各ダイアログ / 履歴削除 起動検証 合格!");
        }
        finally
        {
            if (hadSettingsFile && originalSettingsJson != null)
            {
                File.WriteAllText(RecentFilesService.SettingsFilePath, originalSettingsJson);
            }
            else if (!hadSettingsFile && File.Exists(RecentFilesService.SettingsFilePath))
            {
                try { File.Delete(RecentFilesService.SettingsFilePath); } catch { }
            }
        }
    }

    private static void SaveVisualPng(FrameworkElement visual, string outPath, int width, int height)
    {
        var rtb = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        rtb.Render(visual);
        var enc = new PngBitmapEncoder();
        enc.Frames.Add(BitmapFrame.Create(rtb));
        using var fs = new FileStream(outPath, FileMode.Create, FileAccess.Write);
        enc.Save(fs);
    }

    private static void RunV62FeatureTests(string tempDir)
    {
        Console.WriteLine("[10/10] v6.2 新機能検証 (暗号化・履歴管理・関連付け・縦書き/原稿用紙/方眼紙・INFO 6.2)...");

        // 1. INFO("release") == "6.2" & Excel custom date format accuracy
        var infoWb = new SpreadsheetWorkbookModel();
        infoWb.ActiveSheet.SetCellValue(1, 1, "", "=INFO(\"release\")");
        FormulaEvaluator.RecalculateSheet(infoWb.ActiveSheet, infoWb);
        Assert(infoWb.ActiveSheet.GetCell(1, 1).Value == "6.2", $"INFO(release)不一致: {infoWb.ActiveSheet.GetCell(1, 1).Value}");
        Assert(CellFormatter.FormatValue("39045", "dd/mm/yyyy") == "24/11/2006", $"dd/mm/yyyy 書式不正: {CellFormatter.FormatValue("39045", "dd/mm/yyyy")}");
        Assert(CellFormatter.FormatValue("39045", "yyyy-mm-dd") == "2006-11-24", $"yyyy-mm-dd 書式不正: {CellFormatter.FormatValue("39045", "yyyy-mm-dd")}");
        Assert(CellFormatter.FormatValue("39045", "dd-mm-yy") == "24-11-06", $"dd-mm-yy 書式不正: {CellFormatter.FormatValue("39045", "dd-mm-yy")}");

        // 2. OfficeCryptoService Agile AES-256-CBC + SHA-512 roundtrip (.docx / .xlsx / .pptx)
        var secWord = new WordDocumentModel { Title = "機密仕様書", DocumentPassword = "Hiyori!62" };
        var sp = new WordParagraphModel();
        sp.Runs.Add(new WordRunModel { Text = "暗号化ラウンドトリップ成功テスト", FontSizePt = 12 });
        secWord.Paragraphs.Add(sp);
        secWord.Blocks.Add(sp);
        string encDocx = Path.Combine(tempDir, "secret.docx");
        WordDocumentIO.Save(secWord, encDocx);
        Assert(OfficeCryptoService.IsEncryptedFile(encDocx), "暗号化 .docx が OLE2 暗号パッケージとして検出されない");

        bool threwRequired = false;
        try { WordDocumentIO.Load(encDocx); }
        catch (OfficePasswordException ex) when (ex.Kind == PasswordErrorKind.PasswordRequired) { threwRequired = true; }
        Assert(threwRequired, "パスワード未指定時に PasswordRequired 例外が発生しない");

        bool threwInvalid = false;
        try { WordDocumentIO.Load(encDocx, "WrongPass"); }
        catch (OfficePasswordException ex) when (ex.Kind == PasswordErrorKind.InvalidPassword) { threwInvalid = true; }
        Assert(threwInvalid, "誤パスワード時に InvalidPassword 例外が発生しない");

        WordDocumentModel decWord = WordDocumentIO.Load(encDocx, "Hiyori!62");
        Assert(decWord.Paragraphs.Any(p => p.FullText.Contains("暗号化ラウンドトリップ成功テスト")), "復号 .docx 本文不一致");
        Assert(decWord.DocumentPassword == "Hiyori!62", "復号 .docx パスワード保持失敗");

        var secBook = new SpreadsheetWorkbookModel { DocumentPassword = "CalcPass#2026" };
        secBook.ActiveSheet.SetCellValue(1, 1, "機密売上");
        secBook.ActiveSheet.SetCellValue(1, 2, "123456");
        string encXlsx = Path.Combine(tempDir, "secret.xlsx");
        WorkbookIO.Save(secBook, encXlsx);
        Assert(OfficeCryptoService.IsEncryptedFile(encXlsx), "暗号化 .xlsx 検出失敗");
        SpreadsheetWorkbookModel decBook = WorkbookIO.Load(encXlsx, "CalcPass#2026");
        Assert(decBook.ActiveSheet.GetCell(1, 1).Value == "機密売上" && decBook.ActiveSheet.GetCell(1, 2).Value == "123456", "復号 .xlsx 値不一致");

        var secDeck = new PresentationModel { Title = "秘匿発表", DocumentPassword = "SlidePass@62" };
        secDeck.Slides[0].Shapes[0].Text = "暗号化プレゼン本文";
        string encPptx = Path.Combine(tempDir, "secret.pptx");
        PresentationIO.Save(secDeck, encPptx);
        Assert(OfficeCryptoService.IsEncryptedFile(encPptx), "暗号化 .pptx 検出失敗");
        PresentationModel decDeck = PresentationIO.Load(encPptx, "SlidePass@62");
        Assert(decDeck.Slides[0].Shapes.Any(s => s.Text.Contains("暗号化プレゼン本文")), "復号 .pptx 本文不一致");

        // 3. DocumentHistoryService (record, diff, restore, clear)
        string histDocPath = Path.Combine(tempDir, "history_test.docx");
        try
        {
            var hDoc = new WordDocumentModel();
            var hp1 = new WordParagraphModel();
            hp1.Runs.Add(new WordRunModel { Text = "第1版テキスト" });
            hDoc.Paragraphs.Add(hp1);
            hDoc.Blocks.Add(hp1);
            WordDocumentIO.Save(hDoc, histDocPath);
            var v1 = DocumentHistoryService.RecordVersion(histDocPath, DocumentKind.WordDocument, "段落 1", "初版", HistorySnapshotKind.ManualCheckpoint);
            Assert(v1 != null, "履歴 v1 記録失敗");

            hp1.Runs[0].Text = "第2版に更新したテキスト";
            WordDocumentIO.Save(hDoc, histDocPath);
            var v2 = DocumentHistoryService.RecordVersion(histDocPath, DocumentKind.WordDocument, "段落 1", "更新版", HistorySnapshotKind.AutoOnSave);
            Assert(v2 != null, "履歴 v2 記録失敗");

            var list = DocumentHistoryService.GetVersions(histDocPath);
            Assert(list.Count >= 2, $"履歴件数不足: {list.Count}");

            VersionDiffReport diff = DocumentHistoryService.BuildDiffSummary(
                DocumentHistoryService.GetSnapshotPath(histDocPath, v1!),
                DocumentKind.WordDocument,
                "第2版に更新したテキスト",
                null);
            Assert(diff.AddedLines >= 1 && diff.RemovedLines >= 1, "バージョン差分検出失敗");

            Assert(DocumentHistoryService.RestoreVersion(histDocPath, v1!.VersionId, "段落 1"), "バージョン復元失敗");
            WordDocumentModel restored = WordDocumentIO.Load(histDocPath);
            Assert(restored.Paragraphs.Any(p => p.FullText.Contains("第1版テキスト")), "復元後の本文が初版に戻っていない");
            Assert(DocumentHistoryService.GetVersions(histDocPath).Any(v => v.SnapshotKind == HistorySnapshotKind.PreRestoreBackup), "復元前バックアップ未作成");
        }
        finally
        {
            DocumentHistoryService.ClearHistory(histDocPath);
        }

        // 4. FileAssociationService non-destructive checks
        Assert(FileAssociationService.SupportedExtensions.Count >= 18, "ファイル関連付け対応拡張子数が不足");
        string suiteCmd = FileAssociationService.BuildOpenCommand(DocumentKind.WordDocument, AssociationAppMode.SuiteTabs);
        string writerCmd = FileAssociationService.BuildOpenCommand(DocumentKind.WordDocument, AssociationAppMode.StandaloneApps);
        Assert(suiteCmd.Contains("KanoAyuOffice.App.exe", StringComparison.OrdinalIgnoreCase) && suiteCmd.Contains("\"%1\""), $"Suite関連付けコマンド不正: {suiteCmd}");
        Assert(writerCmd.Contains("KanoAyuOffice.Writer.exe", StringComparison.OrdinalIgnoreCase), $"Writer関連付けコマンド不正: {writerCmd}");
        _ = FileAssociationService.GetAssociatedExtensions();

        // 5. Word Vertical Writing (tbRl) + GenkoYoshi 20x20 + Squared 5mm + Watermark + Border roundtrip
        var vDoc = new WordDocumentModel { Title = "縦書き原稿テスト" };
        vDoc.Section.IsVerticalText = true;
        vDoc.Section.GridMode = WordGridModeKind.Genko20x20;
        vDoc.Section.IsLandscape = true;
        vDoc.Section.PageWidthPt = 841.9;
        vDoc.Section.PageHeightPt = 595.3;
        vDoc.Section.WatermarkText = "社外秘";
        vDoc.Section.HasPageBorder = true;
        vDoc.Section.PageBackgroundHex = "FFFDF7";
        var vp1 = new WordParagraphModel();
        vp1.Runs.Add(new WordRunModel { Text = "「吾輩は猫である。」名前はまだ無い。お兄ーっ、縦書き原稿用紙テストだよ！", FontFamily = "Yu Mincho", FontSizePt = 12 });
        vDoc.Paragraphs.Add(vp1);
        vDoc.Blocks.Add(vp1);

        string vPath = Path.Combine(tempDir, "vertical_genko.docx");
        WordDocumentIO.Save(vDoc, vPath);
        WordDocumentModel vLoaded = WordDocumentIO.Load(vPath);
        Assert(vLoaded.Section.IsVerticalText, ".docx 縦書き (tbRl) 往復失敗");
        Assert(vLoaded.Section.GridMode == WordGridModeKind.Genko20x20, $".docx 原稿用紙モード往復失敗: {vLoaded.Section.GridMode}");
        Assert(vLoaded.Section.WatermarkText == "社外秘" && vLoaded.Section.HasPageBorder, ".docx 透かし/ページ罫線往復失敗");

        DocumentLayout vLayout = LayoutEngine.CalculateLayout(vLoaded);
        Assert(vLayout.Pages.Count >= 1 && vLayout.Pages[0].IsVerticalText && vLayout.Pages[0].GenkoCellPx > 10, "原稿用紙レイアウト計算失敗");
        var vPara = vLayout.Pages[0].Blocks.OfType<ParagraphLayout>().FirstOrDefault();
        Assert(vPara != null && vPara.Lines.Count >= 2 && vPara.Lines[0].X > vPara.Lines[1].X, "縦書き列が右から左へ進行していない");

        Console.WriteLine("  -> v6.2 全新機能検証 (AES-256暗号化・履歴・関連付け・縦書き/原稿用紙/方眼紙) 合格!");
    }

    private static void RenderV62VisualChecks()
    {
        string? samplesDir = Environment.GetEnvironmentVariable("KANOAYU_WEB_SAMPLES_DIR");
        string rendersDir = Environment.GetEnvironmentVariable("KANOAYU_RENDERS_DIR")
            ?? Path.Combine(Path.GetTempPath(), "KanoAyuOffice_v62_Renders");
        Directory.CreateDirectory(rendersDir);

        // A. Render Word Vertical GenkoYoshi 20x20
        var genkoDoc = new WordDocumentModel();
        genkoDoc.Section.IsVerticalText = true;
        genkoDoc.Section.GridMode = WordGridModeKind.Genko20x20;
        genkoDoc.Section.IsLandscape = true;
        genkoDoc.Section.PageWidthPt = 841.9;
        genkoDoc.Section.PageHeightPt = 595.3;
        genkoDoc.Section.MarginTopPt = 42;
        genkoDoc.Section.MarginBottomPt = 42;
        genkoDoc.Section.MarginLeftPt = 42;
        genkoDoc.Section.MarginRightPt = 42;
        var gp1 = new WordParagraphModel();
        gp1.Runs.Add(new WordRunModel { Text = "　春のうららかな午後、窓の外から優しい風が吹き込んできた。", FontFamily = "Yu Mincho", FontSizePt = 12 });
        var gp2 = new WordParagraphModel();
        gp2.Runs.Add(new WordRunModel { Text = "「お兄ーっ！原稿用紙モードと縦書き表示、バッチリ動いてるよっ！」", FontFamily = "Yu Mincho", FontSizePt = 12 });
        var gp3 = new WordParagraphModel();
        gp3.Runs.Add(new WordRunModel { Text = "　句読点（。、）や長音符（ー）、小書きかな（っゃゅょ）も綺麗に整列します。", FontFamily = "Yu Mincho", FontSizePt = 12 });
        foreach (var p in new[] { gp1, gp2, gp3 }) { genkoDoc.Paragraphs.Add(p); genkoDoc.Blocks.Add(p); }
        RenderWordFirstPage(genkoDoc, Path.Combine(rendersDir, "word_vertical_genko.png"));

        // B. Render Word Squared 5mm Paper + Watermark + Page Border
        var sqDoc = new WordDocumentModel();
        sqDoc.Section.GridMode = WordGridModeKind.Squared5mm;
        sqDoc.Section.WatermarkText = "社外秘";
        sqDoc.Section.HasPageBorder = true;
        sqDoc.Section.MarginTopPt = 42;
        sqDoc.Section.MarginBottomPt = 42;
        sqDoc.Section.MarginLeftPt = 42;
        sqDoc.Section.MarginRightPt = 42;
        var sp1 = new WordParagraphModel { HeadingLevel = HeadingLevelKind.Heading1, BottomBorderColorHex = "185ABD" };
        sp1.Runs.Add(new WordRunModel { Text = "方眼紙モード (5mm) 設計書サンプル", IsBold = true, FontSizePt = 18, TextColorHex = "185ABD", FontFamily = "Yu Gothic UI" });
        var sp2 = new WordParagraphModel { ShadingColorHex = "EFF6FF" };
        sp2.Runs.Add(new WordRunModel { Text = "方眼グリッド・ページ罫線・斜め透かし（社外秘）の組み合わせ表示テストです。", FontSizePt = 11, FontFamily = "Yu Gothic UI" });
        foreach (var p in new[] { sp1, sp2 }) { sqDoc.Paragraphs.Add(p); sqDoc.Blocks.Add(p); }
        RenderWordFirstPage(sqDoc, Path.Combine(rendersDir, "word_squared_5mm.png"));

        if (string.IsNullOrWhiteSpace(samplesDir) || !Directory.Exists(samplesDir)) return;

        // C. Open-licensed web samples (.docx, .xlsx, .pptx)
        string pyDocx = Path.Combine(samplesDir, "python_docx_sample.docx");
        if (File.Exists(pyDocx)) RenderWordFirstPage(WordDocumentIO.Load(pyDocx), Path.Combine(rendersDir, "web_docx_python.png"));

        string npoiDocx = Path.Combine(samplesDir, "npoi_word_table.docx");
        if (File.Exists(npoiDocx)) RenderWordFirstPage(WordDocumentIO.Load(npoiDocx), Path.Combine(rendersDir, "web_docx_npoi.png"));

        string npoiFmtXlsx = Path.Combine(samplesDir, "npoi_sample.xlsx");
        if (File.Exists(npoiFmtXlsx)) RenderExcelSheet(WorkbookIO.Load(npoiFmtXlsx), Path.Combine(rendersDir, "web_xlsx_formatting.png"));

        string npoiMergedXlsx = Path.Combine(samplesDir, "npoi_merged.xlsx");
        if (File.Exists(npoiMergedXlsx)) RenderExcelSheet(WorkbookIO.Load(npoiMergedXlsx), Path.Combine(rendersDir, "web_xlsx_merged.png"));

        string pyPptx = Path.Combine(samplesDir, "python_pptx_sample.pptx");
        if (File.Exists(pyPptx)) RenderPptxFirstSlide(pyPptx, Path.Combine(rendersDir, "web_pptx_python.png"));

        string npoiPptx = Path.Combine(samplesDir, "npoi_slide_demo.pptx");
        if (File.Exists(npoiPptx)) RenderPptxFirstSlide(npoiPptx, Path.Combine(rendersDir, "web_pptx_npoi.png"));
    }

    private static void RenderWordFirstPage(WordDocumentModel doc, string outPng)
    {
        DocumentLayout layout = LayoutEngine.CalculateLayout(doc);
        if (layout.Pages.Count == 0) return;

        PageLayout page = layout.Pages[0];
        int w = Math.Max(400, (int)Math.Ceiling(page.Width));
        int h = Math.Max(400, (int)Math.Ceiling(page.Height));
        var canvas = new DocumentPageCanvas { PageData = page, Width = w, Height = h };
        var host = new Border { Width = w, Height = h, Background = Brushes.White, Child = canvas };
        host.Measure(new Size(w, h));
        host.Arrange(new Rect(0, 0, w, h));
        host.UpdateLayout();
        SaveVisualPng(host, outPng, w, h);
    }

    private static void RenderExcelSheet(SpreadsheetWorkbookModel wb, string outPng)
    {
        var grid = new SpreadsheetGridControl { Width = 1100, Height = 640 };
        grid.Bind(wb, wb.ActiveSheet);
        var host = new Border { Width = 1100, Height = 640, Background = Brushes.White, Child = grid };
        host.Measure(new Size(1100, 640));
        host.Arrange(new Rect(0, 0, 1100, 640));
        host.UpdateLayout();
        SaveVisualPng(host, outPng, 1100, 640);
    }

    private static void RenderPptxFirstSlide(string pptxPath, string outPng)
    {
        var ws = new SlideWorkspaceControl { Width = 1160, Height = 700 };
        Assert(ws.LoadFile(pptxPath), $"Webサンプル .pptx 読み込み失敗: {pptxPath}");
        ws.Measure(new Size(1160, 700));
        ws.Arrange(new Rect(0, 0, 1160, 700));
        ws.UpdateLayout();
        SaveVisualPng(ws, outPng, 1160, 700);
    }
}
