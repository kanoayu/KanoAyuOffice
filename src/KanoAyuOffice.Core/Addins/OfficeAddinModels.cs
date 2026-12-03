using System;
using System.Collections.Generic;

namespace KanoAyuOffice.Core.Addins;

public enum OfficeAddinKind
{
    WebManifest,
    VbaAddin
}

public enum OfficeHostKind
{
    Word,
    Excel,
    PowerPoint
}

public enum OfficeCommandActionKind
{
    ShowTaskpane,
    ExecuteFunction
}

public sealed class OfficeAddinCommandModel
{
    public string ControlId { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public string Tooltip { get; set; } = string.Empty;
    public OfficeCommandActionKind ActionKind { get; set; } = OfficeCommandActionKind.ShowTaskpane;
    public string TaskpaneUrl { get; set; } = string.Empty;
    public string FunctionName { get; set; } = string.Empty;
}

public sealed class OfficeAddinEntry
{
    public string Id { get; set; } = Guid.NewGuid().ToString();
    public string Name { get; set; } = string.Empty;
    public string Provider { get; set; } = string.Empty;
    public string Version { get; set; } = "1.0.0.0";
    public string Description { get; set; } = string.Empty;
    public OfficeAddinKind Kind { get; set; } = OfficeAddinKind.WebManifest;
    public List<OfficeHostKind> SupportedHosts { get; set; } = new();
    public string SourcePath { get; set; } = string.Empty;
    public string StartUrl { get; set; } = string.Empty;
    public string FunctionFileUrl { get; set; } = string.Empty;
    public bool IsEnabled { get; set; } = true;
    public bool IsFromMicrosoftOffice { get; set; }
    public List<OfficeAddinCommandModel> Commands { get; set; } = new();
}
