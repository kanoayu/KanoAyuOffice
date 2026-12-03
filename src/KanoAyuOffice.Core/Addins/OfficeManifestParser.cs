using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace KanoAyuOffice.Core.Addins;

/// <summary>
/// Parses standard Microsoft Office Web Add-in XML manifests (OfficeApp v1.1 + VersionOverridesV1_0).
/// </summary>
public static class OfficeManifestParser
{
    public static OfficeAddinEntry Parse(string manifestPath)
    {
        if (!File.Exists(manifestPath))
        {
            throw new FileNotFoundException("マニフェストが見つかりません。", manifestPath);
        }

        var doc = XDocument.Load(manifestPath);
        XElement root = doc.Root ?? throw new InvalidOperationException("無効な OfficeApp マニフェストです。");

        var entry = new OfficeAddinEntry
        {
            Kind = OfficeAddinKind.WebManifest,
            SourcePath = Path.GetFullPath(manifestPath),
            Id = FirstLocalValue(root, "Id") is string id && !string.IsNullOrWhiteSpace(id) ? id : Guid.NewGuid().ToString(),
            Version = FirstLocalValue(root, "Version") ?? "1.0.0.0",
            Provider = FirstLocalValue(root, "ProviderName") ?? "External Provider",
            Name = FirstLocalAttribute(root, "DisplayName", "DefaultValue") ?? Path.GetFileNameWithoutExtension(manifestPath),
            Description = FirstLocalAttribute(root, "Description", "DefaultValue") ?? string.Empty,
            StartUrl = ResolveDefaultSourceLocation(root)
        };

        ParseHosts(root, entry);
        ParseVersionOverrides(root, entry);

        if (entry.Commands.Count == 0 && !string.IsNullOrEmpty(entry.StartUrl))
        {
            entry.Commands.Add(new OfficeAddinCommandModel
            {
                ControlId = "DefaultTaskpane",
                Label = entry.Name,
                Tooltip = entry.Description,
                ActionKind = OfficeCommandActionKind.ShowTaskpane,
                TaskpaneUrl = entry.StartUrl
            });
        }

        return entry;
    }

    private static void ParseHosts(XElement root, OfficeAddinEntry entry)
    {
        foreach (XElement host in root.Descendants().Where(e => e.Name.LocalName == "Host"))
        {
            string? name = host.Attribute("Name")?.Value;
            if (string.IsNullOrEmpty(name)) continue;

            if (name.Equals("Document", StringComparison.OrdinalIgnoreCase)) AddHostOnce(entry, OfficeHostKind.Word);
            else if (name.Equals("Workbook", StringComparison.OrdinalIgnoreCase)) AddHostOnce(entry, OfficeHostKind.Excel);
            else if (name.Equals("Presentation", StringComparison.OrdinalIgnoreCase)) AddHostOnce(entry, OfficeHostKind.PowerPoint);
        }

        if (entry.SupportedHosts.Count == 0)
        {
            entry.SupportedHosts.Add(OfficeHostKind.Word);
        }
    }

    private static void ParseVersionOverrides(XElement root, OfficeAddinEntry entry)
    {
        XElement? vo = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "VersionOverrides");
        if (vo == null) return;

        var urls = BuildResourceMap(vo, "Urls", "Url");
        var shortStrings = BuildResourceMap(vo, "ShortStrings", "String");
        var longStrings = BuildResourceMap(vo, "LongStrings", "String");

        string? funcResid = vo.Descendants().FirstOrDefault(e => e.Name.LocalName == "FunctionFile")?.Attribute("resid")?.Value;
        if (!string.IsNullOrEmpty(funcResid) && urls.TryGetValue(funcResid, out string? funcUrl))
        {
            entry.FunctionFileUrl = funcUrl;
        }

        foreach (XElement ctrl in vo.Descendants().Where(e => e.Name.LocalName == "Control"))
        {
            string id = ctrl.Attribute("id")?.Value ?? string.Empty;
            string? lblResid = ctrl.Elements().FirstOrDefault(e => e.Name.LocalName == "Label")?.Attribute("resid")?.Value;
            string label = (!string.IsNullOrEmpty(lblResid) && shortStrings.TryGetValue(lblResid, out string? ls)) ? ls : id;

            string? tipResid = ctrl.Descendants().FirstOrDefault(e => e.Name.LocalName == "Description")?.Attribute("resid")?.Value;
            string tip = (!string.IsNullOrEmpty(tipResid) && longStrings.TryGetValue(tipResid, out string? lt)) ? lt : string.Empty;

            XElement? action = ctrl.Elements().FirstOrDefault(e => e.Name.LocalName == "Action");
            if (action == null) continue;

            string xsiType = action.Attributes().FirstOrDefault(a => a.Name.LocalName == "type")?.Value ?? string.Empty;
            if (xsiType.Contains("ExecuteFunction", StringComparison.OrdinalIgnoreCase))
            {
                string fnName = action.Elements().FirstOrDefault(e => e.Name.LocalName == "FunctionName")?.Value?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(fnName))
                {
                    entry.Commands.Add(new OfficeAddinCommandModel
                    {
                        ControlId = id,
                        Label = label,
                        Tooltip = tip,
                        ActionKind = OfficeCommandActionKind.ExecuteFunction,
                        FunctionName = fnName
                    });
                }
            }
            else
            {
                string? srcResid = action.Elements().FirstOrDefault(e => e.Name.LocalName == "SourceLocation")?.Attribute("resid")?.Value;
                string url = (!string.IsNullOrEmpty(srcResid) && urls.TryGetValue(srcResid, out string? u)) ? u : entry.StartUrl;
                entry.Commands.Add(new OfficeAddinCommandModel
                {
                    ControlId = id,
                    Label = label,
                    Tooltip = tip,
                    ActionKind = OfficeCommandActionKind.ShowTaskpane,
                    TaskpaneUrl = url
                });
            }
        }
    }

    private static Dictionary<string, string> BuildResourceMap(XElement vo, string containerName, string itemName)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        XElement? res = vo.Descendants().FirstOrDefault(e => e.Name.LocalName == "Resources");
        XElement? container = res?.Elements().FirstOrDefault(e => e.Name.LocalName == containerName);
        if (container == null) return map;

        foreach (XElement item in container.Elements().Where(e => e.Name.LocalName == itemName))
        {
            string? id = item.Attribute("id")?.Value;
            string? def = item.Attribute("DefaultValue")?.Value;
            if (!string.IsNullOrEmpty(id) && def != null)
            {
                map[id] = def;
            }
        }

        return map;
    }

    private static string ResolveDefaultSourceLocation(XElement root)
    {
        XElement? defSettings = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "DefaultSettings");
        return defSettings?.Elements().FirstOrDefault(e => e.Name.LocalName == "SourceLocation")?.Attribute("DefaultValue")?.Value ?? string.Empty;
    }

    private static string? FirstLocalValue(XElement root, string localName) =>
        root.Elements().FirstOrDefault(e => e.Name.LocalName == localName)?.Value?.Trim();

    private static string? FirstLocalAttribute(XElement root, string localName, string attrName) =>
        root.Elements().FirstOrDefault(e => e.Name.LocalName == localName)?.Attribute(attrName)?.Value?.Trim();

    private static void AddHostOnce(OfficeAddinEntry entry, OfficeHostKind host)
    {
        if (!entry.SupportedHosts.Contains(host)) entry.SupportedHosts.Add(host);
    }
}
