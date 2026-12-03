using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.Core.Common;

public enum HistorySnapshotKind
{
    AutoOnSave,
    ManualCheckpoint,
    PreRestoreBackup
}

public sealed class DocumentVersionEntry
{
    public string VersionId { get; set; } = string.Empty;

    public string SnapshotFileName { get; set; } = string.Empty;

    public DateTime Timestamp { get; set; } = DateTime.Now;

    public long FileSizeBytes { get; set; }

    public string SummaryStats { get; set; } = string.Empty;

    public string Comment { get; set; } = string.Empty;

    public HistorySnapshotKind SnapshotKind { get; set; } = HistorySnapshotKind.AutoOnSave;

    public string KindLabel => SnapshotKind switch
    {
        HistorySnapshotKind.ManualCheckpoint => "手動記録",
        HistorySnapshotKind.PreRestoreBackup => "復元前バックアップ",
        _ => "自動保存"
    };

    public string TimestampText => Timestamp.ToString("yyyy/MM/dd HH:mm:ss");

    public string SizeText => FileSizeBytes >= 1024 * 1024
        ? $"{FileSizeBytes / (1024.0 * 1024.0):0.00} MB"
        : $"{Math.Max(1, FileSizeBytes / 1024.0):0.0} KB";
}

public sealed class DocumentHistoryManifest
{
    public string FilePath { get; set; } = string.Empty;

    public string FileName { get; set; } = string.Empty;

    public DocumentKind DocKind { get; set; }

    public List<DocumentVersionEntry> Versions { get; set; } = new();
}

public sealed class VersionDiffReport
{
    public string SnapshotPreview { get; set; } = string.Empty;

    public string DiffSummary { get; set; } = string.Empty;

    public int AddedLines { get; set; }

    public int RemovedLines { get; set; }
}

public static class DocumentHistoryService
{
    private const int MaxAutoSnapshots = 30;
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };

    public static string HistoryRootDirectory => Path.Combine(RecentFilesService.SettingsDirectory, "history");

    public static string GetDocumentFolder(string filePath)
    {
        string normalized = Path.GetFullPath(filePath).ToLowerInvariant();
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes(normalized));
        string id = Convert.ToHexString(hash)[..16].ToLowerInvariant();
        return Path.Combine(HistoryRootDirectory, id);
    }

    public static DocumentVersionEntry? RecordVersion(
        string filePath,
        DocumentKind kind,
        string stats,
        string comment,
        HistorySnapshotKind snapKind)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
        {
            return null;
        }

        try
        {
            string docDir = GetDocumentFolder(filePath);
            Directory.CreateDirectory(docDir);

            DocumentHistoryManifest manifest = LoadManifest(docDir, filePath, kind);
            string ext = Path.GetExtension(filePath);
            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff");
            string versionId = $"v_{stamp}_{Guid.NewGuid().ToString("N")[..4]}";
            string snapName = $"snap_{stamp}{ext}";
            string snapFull = Path.Combine(docDir, snapName);

            File.Copy(filePath, snapFull, overwrite: true);
            long fileLen = new FileInfo(snapFull).Length;

            var entry = new DocumentVersionEntry
            {
                VersionId = versionId,
                SnapshotFileName = snapName,
                Timestamp = DateTime.Now,
                FileSizeBytes = fileLen,
                SummaryStats = stats,
                Comment = string.IsNullOrWhiteSpace(comment) ? "保存スナップショット" : comment.Trim(),
                SnapshotKind = snapKind
            };

            manifest.Versions.Insert(0, entry);
            PruneOldAutoSnapshots(docDir, manifest);
            SaveManifest(docDir, manifest);
            return entry;
        }
        catch
        {
            return null;
        }
    }

    public static List<DocumentVersionEntry> GetVersions(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return new List<DocumentVersionEntry>();
        }

        string docDir = GetDocumentFolder(filePath);
        string manifestPath = Path.Combine(docDir, "manifest.json");
        if (!File.Exists(manifestPath))
        {
            return new List<DocumentVersionEntry>();
        }

        try
        {
            string json = File.ReadAllText(manifestPath);
            DocumentHistoryManifest? m = JsonSerializer.Deserialize<DocumentHistoryManifest>(json);
            if (m == null) return new List<DocumentVersionEntry>();

            return m.Versions
                .Where(v => File.Exists(Path.Combine(docDir, v.SnapshotFileName)))
                .OrderByDescending(v => v.Timestamp)
                .ToList();
        }
        catch
        {
            return new List<DocumentVersionEntry>();
        }
    }

    public static string GetSnapshotPath(string filePath, DocumentVersionEntry entry)
    {
        return Path.Combine(GetDocumentFolder(filePath), entry.SnapshotFileName);
    }

    public static bool RestoreVersion(string targetFilePath, string versionId, string currentStats)
    {
        if (string.IsNullOrWhiteSpace(targetFilePath) || string.IsNullOrWhiteSpace(versionId))
        {
            return false;
        }

        string docDir = GetDocumentFolder(targetFilePath);
        DocumentKind kind = RecentFilesService.DetectDocumentKind(targetFilePath);
        DocumentHistoryManifest manifest = LoadManifest(docDir, targetFilePath, kind);
        DocumentVersionEntry? target = manifest.Versions.FirstOrDefault(v => v.VersionId == versionId);
        if (target == null)
        {
            return false;
        }

        string snapPath = Path.Combine(docDir, target.SnapshotFileName);
        if (!File.Exists(snapPath))
        {
            return false;
        }

        if (File.Exists(targetFilePath))
        {
            RecordVersion(targetFilePath, kind, currentStats, "復元前の自動バックアップ", HistorySnapshotKind.PreRestoreBackup);
        }

        File.Copy(snapPath, targetFilePath, overwrite: true);
        return true;
    }

    public static bool ExportVersion(string filePath, string versionId, string destinationPath)
    {
        if (string.IsNullOrWhiteSpace(filePath) || string.IsNullOrWhiteSpace(destinationPath))
        {
            return false;
        }

        string docDir = GetDocumentFolder(filePath);
        DocumentVersionEntry? target = GetVersions(filePath).FirstOrDefault(v => v.VersionId == versionId);
        if (target == null)
        {
            return false;
        }

        string snapPath = Path.Combine(docDir, target.SnapshotFileName);
        if (!File.Exists(snapPath))
        {
            return false;
        }

        File.Copy(snapPath, destinationPath, overwrite: true);
        return true;
    }

    public static void DeleteVersion(string filePath, string versionId)
    {
        if (string.IsNullOrWhiteSpace(filePath) || string.IsNullOrWhiteSpace(versionId))
        {
            return;
        }

        string docDir = GetDocumentFolder(filePath);
        DocumentKind kind = RecentFilesService.DetectDocumentKind(filePath);
        DocumentHistoryManifest manifest = LoadManifest(docDir, filePath, kind);
        DocumentVersionEntry? target = manifest.Versions.FirstOrDefault(v => v.VersionId == versionId);
        if (target == null)
        {
            return;
        }

        manifest.Versions.Remove(target);
        string snapPath = Path.Combine(docDir, target.SnapshotFileName);
        TryDeleteFile(snapPath);
        SaveManifest(docDir, manifest);
    }

    public static void ClearHistory(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        string docDir = GetDocumentFolder(filePath);
        if (!Directory.Exists(docDir))
        {
            return;
        }

        try
        {
            Directory.Delete(docDir, recursive: true);
        }
        catch
        {
        }
    }

    public static void ClearAllHistory()
    {
        if (!Directory.Exists(HistoryRootDirectory))
        {
            return;
        }

        try
        {
            Directory.Delete(HistoryRootDirectory, recursive: true);
        }
        catch
        {
        }
    }

    public static VersionDiffReport BuildDiffSummary(
        string snapshotPath,
        DocumentKind kind,
        string currentLinesText,
        string? password)
    {
        var report = new VersionDiffReport();
        if (!File.Exists(snapshotPath))
        {
            report.DiffSummary = "スナップショットファイルが見つかりません。";
            return report;
        }

        try
        {
            string snapText = ExtractPlainSummary(snapshotPath, kind, password);
            report.SnapshotPreview = snapText.Length > 2400 ? snapText[..2400] + "\n...（省略）" : snapText;

            string[] oldLines = SplitLines(snapText);
            string[] newLines = SplitLines(currentLinesText);

            var oldSet = new HashSet<string>(oldLines);
            var newSet = new HashSet<string>(newLines);

            var added = newLines.Where(l => !oldSet.Contains(l)).Take(12).ToList();
            var removed = oldLines.Where(l => !newSet.Contains(l)).Take(12).ToList();

            report.AddedLines = newLines.Count(l => !oldSet.Contains(l));
            report.RemovedLines = oldLines.Count(l => !newSet.Contains(l));

            var sb = new StringBuilder();
            sb.AppendLine($"現在との差分: 追加 +{report.AddedLines} 行/項目  /  削除 -{report.RemovedLines} 行/項目");
            sb.AppendLine();

            if (report.AddedLines == 0 && report.RemovedLines == 0)
            {
                sb.AppendLine("現在のドキュメント内容と一致しています。");
            }
            else
            {
                foreach (string r in removed)
                {
                    sb.AppendLine($"- [過去版のみ] {TrimPreview(r)}");
                }

                foreach (string a in added)
                {
                    sb.AppendLine($"+ [現在版で追加] {TrimPreview(a)}");
                }
            }

            report.DiffSummary = sb.ToString().TrimEnd();
            return report;
        }
        catch (OfficePasswordException)
        {
            report.SnapshotPreview = "（パスワード保護されたスナップショットです）";
            report.DiffSummary = "パスワードが異なるため内容プレビューをスキップしました。";
            return report;
        }
        catch (Exception ex)
        {
            report.DiffSummary = $"差分解析エラー: {ex.Message}";
            return report;
        }
    }

    private static string ExtractPlainSummary(string filePath, DocumentKind kind, string? password)
    {
        var sb = new StringBuilder();

        if (kind == DocumentKind.WordDocument)
        {
            WordDocumentModel doc = WordDocumentIO.Load(filePath, password);
            foreach (WordParagraphModel p in doc.Paragraphs)
            {
                if (!string.IsNullOrWhiteSpace(p.FullText))
                {
                    sb.AppendLine(p.FullText);
                }
            }

            return sb.ToString();
        }

        if (kind == DocumentKind.ExcelWorkbook)
        {
            SpreadsheetWorkbookModel wb = WorkbookIO.Load(filePath, password);
            foreach (SpreadsheetWorksheetModel ws in wb.Worksheets)
            {
                sb.AppendLine($"[{ws.Name}]");
                foreach (SpreadsheetCellModel c in ws.Cells.Values.OrderBy(x => x.Row).ThenBy(x => x.Column).Take(120))
                {
                    if (string.IsNullOrEmpty(c.Value) && string.IsNullOrEmpty(c.Formula)) continue;
                    string cellRef = FormulaEvaluator.ToCellReference(c.Row, c.Column);
                    string val = string.IsNullOrEmpty(c.Formula) ? c.Value : $"{c.Formula} => {c.Value}";
                    sb.AppendLine($"  {cellRef}: {val}");
                }
            }

            return sb.ToString();
        }

        PresentationModel pres = PresentationIO.Load(filePath, password);
        for (int i = 0; i < pres.Slides.Count; i++)
        {
            SlideModel s = pres.Slides[i];
            sb.AppendLine($"スライド {i + 1}: {s.Title}");
            foreach (SlideShapeModel sh in s.Shapes)
            {
                if (!string.IsNullOrWhiteSpace(sh.Text))
                {
                    sb.AppendLine($"  - {sh.Text.Replace('\n', ' ')}");
                }
            }
        }

        return sb.ToString();
    }

    private static string[] SplitLines(string text)
    {
        return text.Replace("\r\n", "\n")
            .Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    }

    private static string TrimPreview(string line) => line.Length > 90 ? line[..90] + "..." : line;

    private static DocumentHistoryManifest LoadManifest(string docDir, string filePath, DocumentKind kind)
    {
        string path = Path.Combine(docDir, "manifest.json");
        if (File.Exists(path))
        {
            try
            {
                string json = File.ReadAllText(path);
                DocumentHistoryManifest? loaded = JsonSerializer.Deserialize<DocumentHistoryManifest>(json);
                if (loaded != null)
                {
                    loaded.FilePath = filePath;
                    loaded.FileName = Path.GetFileName(filePath);
                    return loaded;
                }
            }
            catch
            {
            }
        }

        return new DocumentHistoryManifest
        {
            FilePath = filePath,
            FileName = Path.GetFileName(filePath),
            DocKind = kind
        };
    }

    private static void SaveManifest(string docDir, DocumentHistoryManifest manifest)
    {
        string path = Path.Combine(docDir, "manifest.json");
        File.WriteAllText(path, JsonSerializer.Serialize(manifest, JsonOptions));
    }

    private static void PruneOldAutoSnapshots(string docDir, DocumentHistoryManifest manifest)
    {
        var autoEntries = manifest.Versions
            .Where(v => v.SnapshotKind == HistorySnapshotKind.AutoOnSave)
            .OrderByDescending(v => v.Timestamp)
            .ToList();

        if (autoEntries.Count <= MaxAutoSnapshots)
        {
            return;
        }

        foreach (DocumentVersionEntry old in autoEntries.Skip(MaxAutoSnapshots))
        {
            manifest.Versions.Remove(old);
            TryDeleteFile(Path.Combine(docDir, old.SnapshotFileName));
        }
    }

    private static void TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch
        {
        }
    }
}
