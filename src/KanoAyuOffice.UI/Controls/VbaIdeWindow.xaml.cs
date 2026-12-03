using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.VBA;
using KanoAyuOffice.Core.Word;
using Microsoft.Win32;

namespace KanoAyuOffice.UI.Controls;

public partial class VbaIdeWindow : Window
{
    private readonly List<VbaModuleModel> _modules;
    private readonly SpreadsheetWorkbookModel? _workbook;
    private readonly WordDocumentModel? _wordDoc;
    private readonly PresentationModel? _presentation;
    private readonly Action? _onExecutedOrChanged;
    private bool _suppressCodeChange;

    public VbaIdeWindow(
        List<VbaModuleModel> modules,
        SpreadsheetWorkbookModel? workbook = null,
        WordDocumentModel? wordDoc = null,
        PresentationModel? presentation = null,
        Action? onExecutedOrChanged = null)
    {
        InitializeComponent();
        WindowBoundsHelper.FitToWorkArea(this, 920, 580);
        _modules = modules;
        _workbook = workbook;
        _wordDoc = wordDoc;
        _presentation = presentation;
        _onExecutedOrChanged = onExecutedOrChanged;

        if (_modules.Count == 0)
        {
            _modules.Add(new VbaModuleModel { Name = "Module1", Code = GetDefaultSampleForHost() });
        }

        RefreshModuleList(0);
    }

    private string GetDefaultSampleForHost()
    {
        if (_wordDoc != null)
        {
            return "Sub WordSample()\n    ActiveDocument.Paragraphs.Add \"VBAマクロから追加された段落です！\"\n    Debug.Print \"Word Macro OK\"\nEnd Sub\n";
        }

        if (_presentation != null)
        {
            return "Sub SlideSample()\n    Slides.Add\n    Debug.Print \"Slides=\" & Slides.Count\nEnd Sub\n";
        }

        return VbaEditorService.GetSampleMacro();
    }

    private void RefreshModuleList(int selectIndex)
    {
        ModuleListBox.ItemsSource = null;
        ModuleListBox.ItemsSource = _modules;
        if (_modules.Count > 0)
        {
            ModuleListBox.SelectedIndex = Math.Clamp(selectIndex, 0, _modules.Count - 1);
        }

        RefreshSubList();
    }

    private void OnModuleSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (ModuleListBox.SelectedItem is not VbaModuleModel mod) return;
        _suppressCodeChange = true;
        CodeTextBox.Text = mod.Code;
        _suppressCodeChange = false;
        UpdateLineNumbers();
        RefreshSubList();
    }

    private void OnCodeChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressCodeChange || ModuleListBox.SelectedItem is not VbaModuleModel mod) return;
        mod.Code = CodeTextBox.Text;
        ClearRawVbaBytes();
        _onExecutedOrChanged?.Invoke();
        UpdateLineNumbers();
        RefreshSubList();
    }

    private void ClearRawVbaBytes()
    {
        if (_workbook != null) _workbook.RawVbaProjectBytes = null;
        if (_wordDoc != null) _wordDoc.RawVbaProjectBytes = null;
        if (_presentation != null) _presentation.RawVbaProjectBytes = null;
    }

    private void UpdateLineNumbers()
    {
        int lineCount = Math.Max(1, CodeTextBox.Text.Split('\n').Length);
        var sb = new StringBuilder();
        for (int i = 1; i <= lineCount; i++) sb.AppendLine(i.ToString());
        LineNumbersText.Text = sb.ToString();
    }

    private void RefreshSubList()
    {
        string prev = SubCombo.SelectedItem?.ToString() ?? string.Empty;
        var names = VbaEditorService.GetAllProcedures(_modules).Select(p => p.ProcName).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        SubCombo.ItemsSource = names;
        if (names.Count > 0)
        {
            int idx = names.FindIndex(n => n.Equals(prev, StringComparison.OrdinalIgnoreCase));
            SubCombo.SelectedIndex = idx >= 0 ? idx : 0;
        }
    }

    private void OnCodeKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.F5)
        {
            e.Handled = true;
            RunSelectedMacro();
        }
    }

    private void OnRunClick(object sender, RoutedEventArgs e) => RunSelectedMacro();

    private void RunSelectedMacro()
    {
        string? targetSub = SubCombo.SelectedItem?.ToString();
        try
        {
            var rt = BuildRuntime();
            VbaEditorService.ExecuteModules(_modules, targetSub, rt);
            _onExecutedOrChanged?.Invoke();
            AppendDebug($"[完了] プロシージャ '{targetSub ?? "(先頭Sub)"}' を実行しました。");
        }
        catch (Exception ex)
        {
            MessageBox.Show($"VBA実行エラー:\n{ex.Message}", "VBA エラー", MessageBoxButton.OK, MessageBoxImage.Error);
            AppendDebug($"[エラー] {ex.Message}");
        }
    }

    private VbaRuntime BuildRuntime()
    {
        return new VbaRuntime
        {
            Workbook = _workbook,
            WordDocument = _wordDoc,
            Presentation = _presentation,
            OnDebugPrint = s => AppendDebug(s),
            OnMsgBox = (msg, title) =>
            {
                var res = MessageBox.Show(this, msg, string.IsNullOrEmpty(title) ? "KanoAyu VBA" : title, MessageBoxButton.OK, MessageBoxImage.Information);
                return ((int)res).ToString();
            },
            OnInputBox = msg =>
            {
                var promptWin = new Window
                {
                    Title = "InputBox",
                    Width = 360,
                    Height = 160,
                    WindowStartupLocation = WindowStartupLocation.CenterOwner,
                    Owner = this,
                    ResizeMode = ResizeMode.NoResize
                };
                var sp = new StackPanel { Margin = new Thickness(12) };
                sp.Children.Add(new TextBlock { Text = msg, Margin = new Thickness(0, 0, 0, 8), TextWrapping = TextWrapping.Wrap });
                var tb = new TextBox { Margin = new Thickness(0, 0, 0, 10) };
                sp.Children.Add(tb);
                var ok = new Button { Content = "OK", Width = 80, IsDefault = true, HorizontalAlignment = HorizontalAlignment.Right };
                ok.Click += (_, _) => promptWin.DialogResult = true;
                sp.Children.Add(ok);
                promptWin.Content = sp;
                return promptWin.ShowDialog() == true ? tb.Text : string.Empty;
            }
        };
    }

    private void AppendDebug(string text)
    {
        DebugOutputBox.AppendText(text + Environment.NewLine);
        DebugOutputBox.ScrollToEnd();
    }

    private void OnAddModuleClick(object sender, RoutedEventArgs e)
    {
        string name = $"Module{_modules.Count + 1}";
        _modules.Add(new VbaModuleModel { Name = name, Code = $"Sub {name}_Macro()\n    \nEnd Sub\n" });
        ClearRawVbaBytes();
        RefreshModuleList(_modules.Count - 1);
    }

    private void OnDeleteModuleClick(object sender, RoutedEventArgs e)
    {
        if (_modules.Count <= 1 || ModuleListBox.SelectedIndex < 0) return;
        _modules.RemoveAt(ModuleListBox.SelectedIndex);
        ClearRawVbaBytes();
        RefreshModuleList(0);
    }

    private void OnInsertSampleClick(object sender, RoutedEventArgs e)
    {
        if (ModuleListBox.SelectedItem is not VbaModuleModel mod) return;
        mod.Code = GetDefaultSampleForHost();
        _suppressCodeChange = true;
        CodeTextBox.Text = mod.Code;
        _suppressCodeChange = false;
        ClearRawVbaBytes();
        UpdateLineNumbers();
        RefreshSubList();
    }

    private void OnImportModuleClick(object sender, RoutedEventArgs e)
    {
        var ofd = new OpenFileDialog { Filter = "VBA ファイル (*.bas;*.json;*.txt)|*.bas;*.json;*.txt" };
        if (ofd.ShowDialog() != true) return;
        var loaded = VbaEditorService.LoadMacroFromFile(ofd.FileName);
        _modules.Add(new VbaModuleModel { Name = loaded.Name, Code = loaded.Code });
        ClearRawVbaBytes();
        RefreshModuleList(_modules.Count - 1);
    }

    private void OnExportModuleClick(object sender, RoutedEventArgs e)
    {
        if (ModuleListBox.SelectedItem is not VbaModuleModel mod) return;
        var sfd = new SaveFileDialog { Filter = "VBA モジュール (*.bas)|*.bas|JSON (*.json)|*.json", FileName = mod.Name + ".bas" };
        if (sfd.ShowDialog() == true)
        {
            VbaEditorService.SaveMacroToFile(sfd.FileName, mod.Code, mod.Name);
        }
    }

    private void OnImmediateKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            e.Handled = true;
            EvalImmediate();
        }
    }

    private void OnEvalImmediateClick(object sender, RoutedEventArgs e) => EvalImmediate();

    private void EvalImmediate()
    {
        string cmd = ImmediateInputBox.Text.Trim();
        if (string.IsNullOrEmpty(cmd)) return;

        ImmediateLogBox.AppendText($"> {cmd}{Environment.NewLine}");
        try
        {
            string result = VbaEditorService.EvaluateImmediate(cmd, BuildRuntime(), _modules);
            if (!string.IsNullOrEmpty(result))
            {
                ImmediateLogBox.AppendText(result + Environment.NewLine);
            }
        }
        catch (Exception ex)
        {
            ImmediateLogBox.AppendText($"[Error] {ex.Message}{Environment.NewLine}");
        }

        ImmediateInputBox.Clear();
        ImmediateLogBox.ScrollToEnd();
    }
}
