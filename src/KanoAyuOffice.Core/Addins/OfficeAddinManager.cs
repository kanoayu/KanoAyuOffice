using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.VBA;
using Microsoft.Win32;

namespace KanoAyuOffice.Core.Addins;

/// <summary>
/// Manages Web Add-ins (manifest.xml) and Classic VBA Add-ins (.xlam/.dotm/.ppam/.xla) for KanoAyuOffice hosts.
/// </summary>
public static class OfficeAddinManager
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private static int _cacheVersion;
    private static readonly Dictionary<OfficeHostKind, (int Version, List<VbaModuleModel> Modules)> VbaCache = new();

    public static string RegistryFilePath => Path.Combine(RecentFilesService.SettingsDirectory, "addins.json");

    public static List<OfficeAddinEntry> LoadAll()
    {
        try
        {
            if (!File.Exists(RegistryFilePath)) return new List<OfficeAddinEntry>();
            string json = File.ReadAllText(RegistryFilePath);
            return JsonSerializer.Deserialize<List<OfficeAddinEntry>>(json) ?? new List<OfficeAddinEntry>();
        }
        catch
        {
            return new List<OfficeAddinEntry>();
        }
    }

    public static void SaveAll(List<OfficeAddinEntry> entries)
    {
        try
        {
            Directory.CreateDirectory(RecentFilesService.SettingsDirectory);
            File.WriteAllText(RegistryFilePath, JsonSerializer.Serialize(entries, JsonOptions));
            _cacheVersion++;
        }
        catch
        {
        }
    }

    public static OfficeAddinEntry InstallFromFile(string path, bool isFromMicrosoftOffice = false)
    {
        string full = Path.GetFullPath(path);
        if (!File.Exists(full))
        {
            throw new FileNotFoundException("アドインファイルが見つかりません。", full);
        }

        OfficeAddinEntry entry = Path.GetExtension(full).Equals(".xml", StringComparison.OrdinalIgnoreCase)
            ? OfficeManifestParser.Parse(full)
            : ParseVbaAddinMetadata(full);

        entry.IsFromMicrosoftOffice = isFromMicrosoftOffice;
        entry.IsEnabled = true;

        List<OfficeAddinEntry> list = LoadAll();
        list.RemoveAll(a =>
            a.SourcePath.Equals(full, StringComparison.OrdinalIgnoreCase) ||
            (!string.IsNullOrEmpty(a.Id) && a.Id.Equals(entry.Id, StringComparison.OrdinalIgnoreCase)));
        list.Add(entry);
        SaveAll(list);
        return entry;
    }

    public static void SetEnabled(string id, bool enabled)
    {
        List<OfficeAddinEntry> list = LoadAll();
        OfficeAddinEntry? target = list.FirstOrDefault(a => a.Id == id);
        if (target == null) return;

        target.IsEnabled = enabled;
        SaveAll(list);
    }

    public static void Remove(string id)
    {
        List<OfficeAddinEntry> list = LoadAll();
        if (list.RemoveAll(a => a.Id == id) > 0)
        {
            SaveAll(list);
        }
    }

    public static List<OfficeAddinEntry> GetAddinsForHost(OfficeHostKind host, bool enabledOnly = false)
    {
        return LoadAll()
            .Where(a => a.SupportedHosts.Contains(host) && (!enabledOnly || a.IsEnabled))
            .ToList();
    }

    /// <summary>
    /// Scans Windows Microsoft Office WEF Developer registry and Office startup/addins folders read-only to import compatible add-ins.
    /// </summary>
    public static int DiscoverMicrosoftOfficeAddins()
    {
        int discovered = 0;
        var candidatePaths = new List<string>();

        try
        {
            using RegistryKey? devKey = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\WEF\Developer", false);
            if (devKey != null)
            {
                foreach (string valName in devKey.GetValueNames())
                {
                    if (devKey.GetValue(valName) is string p && File.Exists(p))
                    {
                        candidatePaths.Add(p);
                    }
                }
            }
        }
        catch
        {
        }

        string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
        string[] probeDirs =
        {
            Path.Combine(appData, "Microsoft", "Word", "STARTUP"),
            Path.Combine(appData, "Microsoft", "Excel", "XLSTART"),
            Path.Combine(appData, "Microsoft", "AddIns")
        };

        foreach (string dir in probeDirs)
        {
            if (!Directory.Exists(dir)) continue;
            foreach (string file in Directory.EnumerateFiles(dir))
            {
                string ext = Path.GetExtension(file).ToLowerInvariant();
                if (ext is ".xlam" or ".dotm" or ".ppam" or ".xla" or ".xml")
                {
                    candidatePaths.Add(file);
                }
            }
        }

        string pfWordPress = @"C:\Program Files\KanoAyuWordPressCopy\src\manifest.xml";
        if (File.Exists(pfWordPress)) candidatePaths.Add(pfWordPress);

        foreach (string path in candidatePaths.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                InstallFromFile(path, isFromMicrosoftOffice: true);
                discovered++;
            }
            catch
            {
            }
        }

        return discovered;
    }

    public static List<VbaModuleModel> GetEnabledVbaModules(OfficeHostKind host)
    {
        lock (VbaCache)
        {
            if (VbaCache.TryGetValue(host, out var cached) && cached.Version == _cacheVersion)
            {
                return cached.Modules;
            }

            var modules = new List<VbaModuleModel>();
            foreach (OfficeAddinEntry entry in GetAddinsForHost(host, enabledOnly: true))
            {
                if (entry.Kind != OfficeAddinKind.VbaAddin || !File.Exists(entry.SourcePath)) continue;
                modules.AddRange(ExtractVbaModulesFromFile(entry.SourcePath));
            }

            VbaCache[host] = (_cacheVersion, modules);
            return modules;
        }
    }

    public static List<VbaModuleModel> ExtractVbaModulesFromFile(string path)
    {
        var result = new List<VbaModuleModel>();
        if (!File.Exists(path)) return result;

        string ext = Path.GetExtension(path).ToLowerInvariant();
        try
        {
            if (ext is ".xlam" or ".xlsm")
            {
                using var doc = SpreadsheetDocument.Open(path, false);
                var vbaPart = doc.WorkbookPart?.VbaProjectPart;
                if (vbaPart != null) result.AddRange(ReadVbaStream(vbaPart));
            }
            else if (ext is ".dotm" or ".docm")
            {
                using var doc = WordprocessingDocument.Open(path, false);
                var vbaPart = doc.MainDocumentPart?.VbaProjectPart;
                if (vbaPart != null) result.AddRange(ReadVbaStream(vbaPart));
            }
            else if (ext is ".ppam" or ".pptm")
            {
                using var doc = PresentationDocument.Open(path, false);
                var vbaPart = doc.PresentationPart?.VbaProjectPart;
                if (vbaPart != null) result.AddRange(ReadVbaStream(vbaPart));
            }
            else if (ext == ".xla")
            {
                result.AddRange(VbaProjectBinaryCodec.ExtractModules(File.ReadAllBytes(path)));
            }
        }
        catch
        {
        }

        return result;
    }

    private static List<VbaModuleModel> ReadVbaStream(VbaProjectPart vbaPart)
    {
        using Stream stream = vbaPart.GetStream();
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return VbaProjectBinaryCodec.ExtractModules(ms.ToArray());
    }

    private static OfficeAddinEntry ParseVbaAddinMetadata(string path)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        OfficeHostKind host = ext switch
        {
            ".dotm" or ".docm" => OfficeHostKind.Word,
            ".ppam" or ".pptm" => OfficeHostKind.PowerPoint,
            _ => OfficeHostKind.Excel
        };

        return new OfficeAddinEntry
        {
            Id = "vba:" + Path.GetFileName(path).ToLowerInvariant(),
            Name = Path.GetFileNameWithoutExtension(path),
            Provider = "Office VBA Add-in",
            Version = "1.0",
            Description = $"{ext.TrimStart('.').ToUpperInvariant()} クラシック Office マクロアドイン",
            Kind = OfficeAddinKind.VbaAddin,
            SupportedHosts = new List<OfficeHostKind> { host },
            SourcePath = path
        };
    }
}
