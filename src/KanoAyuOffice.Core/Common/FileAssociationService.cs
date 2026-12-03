using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using KanoAyuOffice.Core.Models;
using Microsoft.Win32;

namespace KanoAyuOffice.Core.Common;

public enum AssociationAppMode
{
    SuiteTabs,
    StandaloneApps
}

public sealed record FileAssociationDescriptor(
    string Extension,
    string Description,
    DocumentKind Kind,
    string ProgId,
    string FriendlyType);

[SupportedOSPlatform("windows")]
public static class FileAssociationService
{
    private const string ProgramFilesInstallDir = @"C:\Program Files\KanoAyuOffice";
    private const string BackupValueName = "KanoAyuBackupProgId";
    private const string RegisteredAppName = "KanoAyuOffice";
    private const string CapabilitiesSubKey = @"Software\KanoAyuOffice\Capabilities";

    public static readonly IReadOnlyList<FileAssociationDescriptor> SupportedExtensions = new[]
    {
        new FileAssociationDescriptor(".docx", "Word 文書 (.docx)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),
        new FileAssociationDescriptor(".docm", "マクロ有効 Word 文書 (.docm)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),
        new FileAssociationDescriptor(".dotx", "Word テンプレート (.dotx)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),
        new FileAssociationDescriptor(".doc", "Word 97-2003 文書 (.doc)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),
        new FileAssociationDescriptor(".rtf", "リッチ テキスト (.rtf)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),
        new FileAssociationDescriptor(".jtd", "一太郎文書 (.jtd)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),
        new FileAssociationDescriptor(".jfw", "一太郎旧形式 (.jfw)", DocumentKind.WordDocument, "KanoAyuOffice.Document", "KanoAyuOffice Word 文書"),

        new FileAssociationDescriptor(".xlsx", "Excel ブック (.xlsx)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".xlsm", "マクロ有効 Excel ブック (.xlsm)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".xltx", "Excel テンプレート (.xltx)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".xls", "Excel 97-2003 ブック (.xls)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".csv", "CSV テキスト (.csv)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".tsv", "TSV タブ区切り (.tsv)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".wk1", "Lotus 1-2-3 (.wk1)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),
        new FileAssociationDescriptor(".123", "Lotus 1-2-3 (.123)", DocumentKind.ExcelWorkbook, "KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック"),

        new FileAssociationDescriptor(".pptx", "PowerPoint プレゼンテーション (.pptx)", DocumentKind.PowerPointPresentation, "KanoAyuOffice.Presentation", "KanoAyuOffice PowerPoint スライド"),
        new FileAssociationDescriptor(".pptm", "マクロ有効プレゼンテーション (.pptm)", DocumentKind.PowerPointPresentation, "KanoAyuOffice.Presentation", "KanoAyuOffice PowerPoint スライド"),
        new FileAssociationDescriptor(".potx", "PowerPoint テンプレート (.potx)", DocumentKind.PowerPointPresentation, "KanoAyuOffice.Presentation", "KanoAyuOffice PowerPoint スライド"),
        new FileAssociationDescriptor(".ppt", "PowerPoint 97-2003 (.ppt)", DocumentKind.PowerPointPresentation, "KanoAyuOffice.Presentation", "KanoAyuOffice PowerPoint スライド")
    };

    [DllImport("shell32.dll", CharSet = CharSet.Auto, SetLastError = true)]
    private static extern void SHChangeNotify(uint wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);

    public static string ResolveExecutablePath(DocumentKind kind, AssociationAppMode mode)
    {
        string exeName = mode == AssociationAppMode.SuiteTabs
            ? "KanoAyuOffice.App.exe"
            : kind switch
            {
                DocumentKind.ExcelWorkbook => "KanoAyuOffice.Calc.exe",
                DocumentKind.PowerPointPresentation => "KanoAyuOffice.Slide.exe",
                _ => "KanoAyuOffice.Writer.exe"
            };

        string installed = Path.Combine(ProgramFilesInstallDir, exeName);
        if (File.Exists(installed))
        {
            return installed;
        }

        string local = Path.Combine(AppContext.BaseDirectory, exeName);
        if (File.Exists(local))
        {
            return local;
        }

        string fallback = Path.Combine(AppContext.BaseDirectory, "KanoAyuOffice.App.exe");
        return File.Exists(fallback) ? fallback : installed;
    }

    public static string BuildOpenCommand(DocumentKind kind, AssociationAppMode mode)
    {
        string exePath = ResolveExecutablePath(kind, mode);
        return $"\"{exePath}\" \"%1\"";
    }

    public static HashSet<string> GetAssociatedExtensions()
    {
        var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (FileAssociationDescriptor desc in SupportedExtensions)
        {
            using RegistryKey? extKey = Registry.CurrentUser.OpenSubKey($@"Software\Classes\{desc.Extension}", writable: false);
            string? val = extKey?.GetValue(string.Empty) as string;
            if (!string.IsNullOrEmpty(val) && val.StartsWith("KanoAyuOffice.", StringComparison.OrdinalIgnoreCase))
            {
                result.Add(desc.Extension);
            }
        }

        return result;
    }

    public static int ApplyAssociations(IEnumerable<string> extensions, AssociationAppMode mode)
    {
        var selectedSet = new HashSet<string>(extensions, StringComparer.OrdinalIgnoreCase);
        int applied = 0;

        RegisterProgId("KanoAyuOffice.Document", "KanoAyuOffice Word 文書", DocumentKind.WordDocument, mode);
        RegisterProgId("KanoAyuOffice.Workbook", "KanoAyuOffice Excel ブック", DocumentKind.ExcelWorkbook, mode);
        RegisterProgId("KanoAyuOffice.Presentation", "KanoAyuOffice PowerPoint スライド", DocumentKind.PowerPointPresentation, mode);

        RegisterCapabilities(selectedSet);

        foreach (FileAssociationDescriptor desc in SupportedExtensions)
        {
            if (selectedSet.Contains(desc.Extension))
            {
                BindExtension(desc);
                applied++;
            }
            else
            {
                UnbindExtension(desc);
            }
        }

        NotifyShellChanged();
        return applied;
    }

    public static void RemoveAllAssociations()
    {
        foreach (FileAssociationDescriptor desc in SupportedExtensions)
        {
            UnbindExtension(desc);
        }

        TryDeleteSubKeyTree(@"Software\Classes\KanoAyuOffice.Document");
        TryDeleteSubKeyTree(@"Software\Classes\KanoAyuOffice.Workbook");
        TryDeleteSubKeyTree(@"Software\Classes\KanoAyuOffice.Presentation");
        TryDeleteSubKeyTree(@"Software\KanoAyuOffice");

        using RegistryKey? regApps = Registry.CurrentUser.OpenSubKey(@"Software\RegisteredApplications", writable: true);
        regApps?.DeleteValue(RegisteredAppName, throwOnMissingValue: false);

        NotifyShellChanged();
    }

    private static void RegisterProgId(string progId, string friendlyName, DocumentKind kind, AssociationAppMode mode)
    {
        string exePath = ResolveExecutablePath(kind, mode);

        using RegistryKey progKey = Registry.CurrentUser.CreateSubKey($@"Software\Classes\{progId}");
        progKey.SetValue(string.Empty, friendlyName);

        using RegistryKey iconKey = progKey.CreateSubKey("DefaultIcon");
        iconKey.SetValue(string.Empty, $"\"{exePath}\",0");

        using RegistryKey cmdKey = progKey.CreateSubKey(@"shell\open\command");
        cmdKey.SetValue(string.Empty, $"\"{exePath}\" \"%1\"");
    }

    private static void RegisterCapabilities(HashSet<string> selectedSet)
    {
        using RegistryKey capKey = Registry.CurrentUser.CreateSubKey(CapabilitiesSubKey);
        capKey.SetValue("ApplicationName", "KanoAyuOffice");
        capKey.SetValue("ApplicationDescription", "KanoAyuOffice v6.2 — Word / Excel / PowerPoint 互換統合スイート");

        using RegistryKey assocKey = capKey.CreateSubKey("FileAssociations");
        foreach (FileAssociationDescriptor desc in SupportedExtensions)
        {
            if (selectedSet.Count == 0 || selectedSet.Contains(desc.Extension))
            {
                assocKey.SetValue(desc.Extension, desc.ProgId);
            }
        }

        using RegistryKey regApps = Registry.CurrentUser.CreateSubKey(@"Software\RegisteredApplications");
        regApps.SetValue(RegisteredAppName, CapabilitiesSubKey);
    }

    private static void BindExtension(FileAssociationDescriptor desc)
    {
        using RegistryKey extKey = Registry.CurrentUser.CreateSubKey($@"Software\Classes\{desc.Extension}");
        string? existing = extKey.GetValue(string.Empty) as string;

        if (!string.IsNullOrEmpty(existing) &&
            !existing.StartsWith("KanoAyuOffice.", StringComparison.OrdinalIgnoreCase) &&
            extKey.GetValue(BackupValueName) == null)
        {
            extKey.SetValue(BackupValueName, existing);
        }

        extKey.SetValue(string.Empty, desc.ProgId);

        using RegistryKey openWith = extKey.CreateSubKey("OpenWithProgids");
        openWith.SetValue(desc.ProgId, string.Empty, RegistryValueKind.String);
    }

    private static void UnbindExtension(FileAssociationDescriptor desc)
    {
        using RegistryKey? extKey = Registry.CurrentUser.OpenSubKey($@"Software\Classes\{desc.Extension}", writable: true);
        if (extKey == null)
        {
            return;
        }

        string? current = extKey.GetValue(string.Empty) as string;
        if (!string.IsNullOrEmpty(current) && current.StartsWith("KanoAyuOffice.", StringComparison.OrdinalIgnoreCase))
        {
            string? backup = extKey.GetValue(BackupValueName) as string;
            if (!string.IsNullOrEmpty(backup))
            {
                extKey.SetValue(string.Empty, backup);
                extKey.DeleteValue(BackupValueName, throwOnMissingValue: false);
            }
            else
            {
                extKey.DeleteValue(string.Empty, throwOnMissingValue: false);
            }
        }

        using RegistryKey? openWith = extKey.OpenSubKey("OpenWithProgids", writable: true);
        openWith?.DeleteValue(desc.ProgId, throwOnMissingValue: false);
    }

    private static void TryDeleteSubKeyTree(string subKey)
    {
        try
        {
            Registry.CurrentUser.DeleteSubKeyTree(subKey, throwOnMissingSubKey: false);
        }
        catch
        {
        }
    }

    private static void NotifyShellChanged()
    {
        try
        {
            SHChangeNotify(0x08000000, 0, IntPtr.Zero, IntPtr.Zero);
        }
        catch
        {
        }
    }
}
