using System.IO;
using System.Text.Json;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Common;

public sealed class RecentFileEntry
{
    public string FilePath { get; set; } = string.Empty;
    public string FileName { get; set; } = string.Empty;
    public DocumentKind DocKind { get; set; }
    public DateTime LastOpened { get; set; } = DateTime.Now;
}

public sealed class AppSettingsModel
{
    public List<RecentFileEntry> RecentFiles { get; set; } = new();
    public string DefaultAuthor { get; set; } = "KanoAyu";
    public bool ShowWordRuler { get; set; } = true;
    public bool ShowFormulaBar { get; set; } = true;
    public double DefaultZoom { get; set; } = 1.0;
}

public static class RecentFilesService
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };

    public static string SettingsDirectory => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        "KanoAyuOffice");

    public static string SettingsFilePath => Path.Combine(SettingsDirectory, "settings.json");

    public static AppSettingsModel Load()
    {
        try
        {
            if (!File.Exists(SettingsFilePath))
            {
                return new AppSettingsModel();
            }

            string json = File.ReadAllText(SettingsFilePath);
            return JsonSerializer.Deserialize<AppSettingsModel>(json) ?? new AppSettingsModel();
        }
        catch
        {
            return new AppSettingsModel();
        }
    }

    public static void Save(AppSettingsModel settings)
    {
        try
        {
            Directory.CreateDirectory(SettingsDirectory);
            string json = JsonSerializer.Serialize(settings, JsonOptions);
            File.WriteAllText(SettingsFilePath, json);
        }
        catch
        {
        }
    }

    public static void AddRecent(string filePath, DocumentKind kind)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        var settings = Load();
        settings.RecentFiles.RemoveAll(r => r.FilePath.Equals(filePath, StringComparison.OrdinalIgnoreCase));
        settings.RecentFiles.Insert(0, new RecentFileEntry
        {
            FilePath = filePath,
            FileName = Path.GetFileName(filePath),
            DocKind = kind,
            LastOpened = DateTime.Now
        });

        if (settings.RecentFiles.Count > 20)
        {
            settings.RecentFiles.RemoveRange(20, settings.RecentFiles.Count - 20);
        }

        Save(settings);
    }

    public static void RemoveRecent(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath)) return;

        AppSettingsModel settings = Load();
        settings.RecentFiles.RemoveAll(r => r.FilePath.Equals(filePath, StringComparison.OrdinalIgnoreCase));
        Save(settings);
    }

    public static void ClearRecent()
    {
        AppSettingsModel settings = Load();
        settings.RecentFiles.Clear();
        Save(settings);
    }

    public static DocumentKind DetectDocumentKind(string filePath)
    {
        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext switch
        {
            ".xlsx" or ".xlsm" or ".xltx" or ".xls" or ".wk1" or ".wk3" or ".wk4" or ".123" or ".wks" or ".csv" or ".tsv" => DocumentKind.ExcelWorkbook,
            ".pptx" or ".pptm" or ".potx" or ".ppt" => DocumentKind.PowerPointPresentation,
            _ => DocumentKind.WordDocument
        };
    }
}
