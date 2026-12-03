namespace KanoAyuOffice.Core.VBA;

public enum VbaModuleKind
{
    Standard,
    Worksheet,
    ThisWorkbook,
    Document,
    Class
}

public sealed class VbaModuleModel
{
    public string Name { get; set; } = "Module1";
    public VbaModuleKind Kind { get; set; } = VbaModuleKind.Standard;
    public string Code { get; set; } = string.Empty;
}
