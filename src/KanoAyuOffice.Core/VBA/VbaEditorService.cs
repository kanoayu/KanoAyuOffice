using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.Core.VBA;

public sealed class VbaMacroFile
{
    public string Name { get; set; } = "Module1";
    public string Code { get; set; } = string.Empty;
    public DateTime LastModified { get; set; } = DateTime.Now;
}

public sealed class VbaEditorService
{
    public static List<string> GetSubNames(string sourceCode)
    {
        var result = new List<string>();
        if (string.IsNullOrWhiteSpace(sourceCode))
        {
            return result;
        }

        try
        {
            var tokens = new VbaLexer(sourceCode).Tokenize();
            var program = new VbaParser(tokens).ParseProgram();

            foreach (var decl in program.Declarations)
            {
                if (decl is VbaSubDecl sub)
                {
                    result.Add(sub.Name);
                }
            }

            if (result.Count > 0)
            {
                return result;
            }
        }
        catch
        {
        }

        var lines = sourceCode.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (string line in lines)
        {
            string trimmed = line.Trim();
            if (trimmed.StartsWith("Public ", StringComparison.OrdinalIgnoreCase)) trimmed = trimmed.Substring(7).TrimStart();
            else if (trimmed.StartsWith("Private ", StringComparison.OrdinalIgnoreCase)) trimmed = trimmed.Substring(8).TrimStart();

            if (trimmed.StartsWith("Sub ", StringComparison.OrdinalIgnoreCase))
            {
                var parts = trimmed.Substring(4).Split(new[] { '(', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length > 0 && !result.Contains(parts[0], StringComparer.OrdinalIgnoreCase))
                {
                    result.Add(parts[0]);
                }
            }
        }

        return result;
    }

    public static List<(string ModuleName, string ProcName)> GetAllProcedures(IEnumerable<VbaModuleModel> modules)
    {
        var list = new List<(string, string)>();
        foreach (var mod in modules)
        {
            foreach (string proc in GetSubNames(mod.Code))
            {
                list.Add((mod.Name, proc));
            }
        }

        return list;
    }

    public static void ExecuteMacro(
        string sourceCode,
        string? subName,
        SpreadsheetWorkbookModel workbook,
        Action<string>? onDebugPrint = null,
        Func<string, string, string>? onMsgBox = null,
        Func<string, string>? onInputBox = null)
    {
        if (string.IsNullOrWhiteSpace(sourceCode))
        {
            throw new ArgumentException("マクロコードが入力されていません。", nameof(sourceCode));
        }

        var runtime = new VbaRuntime
        {
            Workbook = workbook,
            OnDebugPrint = onDebugPrint,
            OnMsgBox = onMsgBox,
            OnInputBox = onInputBox
        };

        ExecuteModules(new[] { new VbaModuleModel { Name = "Module1", Code = sourceCode } }, subName, runtime);
    }

    public static void ExecuteModules(
        IEnumerable<VbaModuleModel> modules,
        string? subName,
        VbaRuntime runtime)
    {
        var programs = new List<VbaProgram>();
        VbaSubDecl? firstSub = null;

        foreach (var mod in modules)
        {
            if (string.IsNullOrWhiteSpace(mod.Code)) continue;
            var tokens = new VbaLexer(mod.Code).Tokenize();
            var program = new VbaParser(tokens).ParseProgram();
            programs.Add(program);
            firstSub ??= program.Declarations.OfType<VbaSubDecl>().FirstOrDefault();
        }

        var interpreter = new VbaInterpreter(runtime);
        interpreter.ExecutePrograms(programs);

        string? targetSub = !string.IsNullOrEmpty(subName) ? subName : firstSub?.Name;
        if (!string.IsNullOrEmpty(targetSub))
        {
            interpreter.ExecuteSub(targetSub);
        }
    }

    public static void ExecuteWordMacro(
        IEnumerable<VbaModuleModel> modules,
        string? subName,
        WordDocumentModel document,
        Action<string>? onDebugPrint = null,
        Func<string, string, string>? onMsgBox = null,
        Func<string, string>? onInputBox = null)
    {
        var runtime = new VbaRuntime
        {
            WordDocument = document,
            OnDebugPrint = onDebugPrint,
            OnMsgBox = onMsgBox,
            OnInputBox = onInputBox
        };
        ExecuteModules(modules, subName, runtime);
    }

    public static void ExecuteSlideMacro(
        IEnumerable<VbaModuleModel> modules,
        string? subName,
        PresentationModel presentation,
        Action<string>? onDebugPrint = null,
        Func<string, string, string>? onMsgBox = null,
        Func<string, string>? onInputBox = null)
    {
        var runtime = new VbaRuntime
        {
            Presentation = presentation,
            OnDebugPrint = onDebugPrint,
            OnMsgBox = onMsgBox,
            OnInputBox = onInputBox
        };
        ExecuteModules(modules, subName, runtime);
    }

    public static string EvaluateImmediate(
        string commandLine,
        VbaRuntime runtime,
        IEnumerable<VbaModuleModel>? modules = null)
    {
        string trimmed = commandLine.Trim();
        if (string.IsNullOrEmpty(trimmed)) return string.Empty;

        var interpreter = new VbaInterpreter(runtime);
        if (modules != null)
        {
            var progs = new List<VbaProgram>();
            foreach (var mod in modules)
            {
                if (string.IsNullOrWhiteSpace(mod.Code)) continue;
                progs.Add(new VbaParser(new VbaLexer(mod.Code).Tokenize()).ParseProgram());
            }

            interpreter.ExecutePrograms(progs);
        }

        if (trimmed.StartsWith('?'))
        {
            string exprSrc = trimmed.Substring(1).Trim();
            var tokens = new VbaLexer(exprSrc).Tokenize();
            var expr = new VbaParser(tokens).ParseExpression();
            return VbaValueHelper.ToStr(interpreter.EvaluateExprPublic(expr));
        }

        var prog = new VbaParser(new VbaLexer(trimmed).Tokenize()).ParseProgram();
        foreach (var decl in prog.Declarations)
        {
            interpreter.ExecuteStatementPublic(decl);
        }

        return string.Empty;
    }

    public static object? TryExecuteFunction(
        string sourceCode,
        string functionName,
        SpreadsheetWorkbookModel workbook,
        params object?[] args)
    {
        if (string.IsNullOrWhiteSpace(sourceCode) || string.IsNullOrWhiteSpace(functionName))
        {
            return null;
        }

        try
        {
            var runtime = new VbaRuntime { Workbook = workbook };
            var tokens = new VbaLexer(sourceCode).Tokenize();
            var program = new VbaParser(tokens).ParseProgram();
            var interpreter = new VbaInterpreter(runtime);
            interpreter.Execute(program);
            return interpreter.ExecuteFunction(functionName, args);
        }
        catch
        {
            return null;
        }
    }

    public static string GetSampleMacro()
    {
        return @"' ====================================================
' KanoAyuOffice VBA マクロサンプル
' ====================================================

Sub HelloWorld()
    MsgBox ""こんにちは！KanoAyuOffice VBA互換マクロへようこそ！"", ""KanoAyu VBA""
End Sub

Sub FillTestData()
    Dim i As Integer
    For i = 1 To 10
        Cells(i, 1).Value = ""項目 "" & i
        Cells(i, 2).Value = i * 100
    Next i
    MsgBox ""テストデータを10行分書き込みました！"", ""完了""
End Sub

Sub CalculateSummary()
    Dim total As Double
    Dim r As Integer
    total = 0
    For r = 1 To 10
        total = total + Cells(r, 2).Value
    Next r
    Cells(11, 1).Value = ""合計""
    Cells(11, 2).Value = total
    MsgBox ""合計: "" & total, ""集計完了""
End Sub
";
    }

    public static void SaveMacroToFile(string filePath, string sourceCode, string macroName = "Module1")
    {
        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext == ".bas")
        {
            File.WriteAllText(filePath, $"Attribute VB_Name = \"{macroName}\"\r\n" + sourceCode);
            return;
        }

        var model = new VbaMacroFile
        {
            Name = macroName,
            Code = sourceCode,
            LastModified = DateTime.Now
        };

        string json = JsonSerializer.Serialize(model, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(filePath, json);
    }

    public static VbaMacroFile LoadMacroFromFile(string filePath)
    {
        if (!File.Exists(filePath))
        {
            return new VbaMacroFile();
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext == ".json")
        {
            string json = File.ReadAllText(filePath);
            return JsonSerializer.Deserialize<VbaMacroFile>(json) ?? new VbaMacroFile();
        }

        string code = File.ReadAllText(filePath);
        string name = Path.GetFileNameWithoutExtension(filePath);
        var lines = code.Replace("\r\n", "\n").Split('\n').ToList();
        lines.RemoveAll(l => l.TrimStart().StartsWith("Attribute VB_", StringComparison.OrdinalIgnoreCase));

        return new VbaMacroFile
        {
            Name = name,
            Code = string.Join(Environment.NewLine, lines).TrimStart(),
            LastModified = File.GetLastWriteTime(filePath)
        };
    }
}
