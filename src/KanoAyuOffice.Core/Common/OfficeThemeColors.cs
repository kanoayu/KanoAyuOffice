using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace KanoAyuOffice.Core.Common;

public sealed class OfficeThemePalette
{
    public Dictionary<string, string> Colors { get; } = new(StringComparer.OrdinalIgnoreCase)
    {
        ["dk1"] = "000000",
        ["tx1"] = "000000",
        ["lt1"] = "FFFFFF",
        ["bg1"] = "FFFFFF",
        ["dk2"] = "0E2841",
        ["tx2"] = "0E2841",
        ["lt2"] = "E8E8E8",
        ["bg2"] = "E8E8E8",
        ["accent1"] = "156082",
        ["accent2"] = "E97132",
        ["accent3"] = "196B24",
        ["accent4"] = "0F9ED5",
        ["accent5"] = "A02B93",
        ["accent6"] = "4EA72E",
        ["hlink"] = "467886",
        ["folHlink"] = "96607D"
    };

    public string MajorFont { get; set; } = "Yu Gothic";
    public string MinorFont { get; set; } = "Yu Gothic";

    public static OfficeThemePalette FromThemePart(ThemePart? themePart)
    {
        var palette = new OfficeThemePalette();
        if (themePart?.Theme == null)
        {
            return palette;
        }

        try
        {
            using var stream = themePart.GetStream();
            var xdoc = XDocument.Load(stream);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";

            var clrScheme = xdoc.Descendants(a + "clrScheme").FirstOrDefault();
            if (clrScheme != null)
            {
                foreach (var elem in clrScheme.Elements())
                {
                    string key = elem.Name.LocalName;
                    var srgb = elem.Element(a + "srgbClr")?.Attribute("val")?.Value;
                    var sys = elem.Element(a + "sysClr")?.Attribute("lastClr")?.Value;
                    string? hex = srgb ?? sys;
                    if (!string.IsNullOrEmpty(hex))
                    {
                        palette.Colors[key] = hex;
                        if (key == "dk1") palette.Colors["tx1"] = hex;
                        if (key == "lt1") palette.Colors["bg1"] = hex;
                        if (key == "dk2") palette.Colors["tx2"] = hex;
                        if (key == "lt2") palette.Colors["bg2"] = hex;
                    }
                }
            }

            var majorFont = xdoc.Descendants(a + "majorFont").FirstOrDefault();
            if (majorFont != null)
            {
                string? ea = majorFont.Elements(a + "font")
                    .FirstOrDefault(e => (string?)e.Attribute("script") == "Jpan")
                    ?.Attribute("typeface")?.Value;
                string? latin = majorFont.Element(a + "latin")?.Attribute("typeface")?.Value;
                if (!string.IsNullOrEmpty(ea)) palette.MajorFont = ea;
                else if (!string.IsNullOrEmpty(latin)) palette.MajorFont = latin;
            }

            var minorFont = xdoc.Descendants(a + "minorFont").FirstOrDefault();
            if (minorFont != null)
            {
                string? ea = minorFont.Elements(a + "font")
                    .FirstOrDefault(e => (string?)e.Attribute("script") == "Jpan")
                    ?.Attribute("typeface")?.Value;
                string? latin = minorFont.Element(a + "latin")?.Attribute("typeface")?.Value;
                if (!string.IsNullOrEmpty(ea)) palette.MinorFont = ea;
                else if (!string.IsNullOrEmpty(latin)) palette.MinorFont = latin;
            }
        }
        catch
        {
        }

        return palette;
    }

    public string ResolveThemeIndex(uint themeIdx, double tint = 0.0)
    {
        string key = themeIdx switch
        {
            0 => "lt1",
            1 => "dk1",
            2 => "lt2",
            3 => "dk2",
            4 => "accent1",
            5 => "accent2",
            6 => "accent3",
            7 => "accent4",
            8 => "accent5",
            9 => "accent6",
            10 => "hlink",
            11 => "folHlink",
            _ => "dk1"
        };

        string baseHex = Colors.TryGetValue(key, out var hex) ? hex : "000000";
        return Math.Abs(tint) > 0.0001 ? ApplyTint(baseHex, tint) : baseHex;
    }

    public string ResolveSchemeName(string? schemeName, double lumMod = 1.0, double lumOff = 0.0)
    {
        if (string.IsNullOrEmpty(schemeName))
        {
            return "000000";
        }

        string mapped = schemeName switch
        {
            "bg1" => "lt1",
            "tx1" => "dk1",
            "bg2" => "lt2",
            "tx2" => "dk2",
            _ => schemeName
        };

        string baseHex = Colors.TryGetValue(mapped, out var hex)
            ? hex
            : (mapped.Equals("lt1", StringComparison.OrdinalIgnoreCase) ? "FFFFFF" : "000000");
        if (Math.Abs(lumMod - 1.0) > 0.0001 || Math.Abs(lumOff) > 0.0001)
        {
            return ApplyLumModOff(baseHex, lumMod, lumOff);
        }

        return baseHex;
    }

    public static string ApplyTint(string hex, double tint)
    {
        ParseHexRgb(hex, out double r, out double g, out double b);
        RgbToHls(r, g, b, out double h, out double l, out double s);

        double newL = tint < 0
            ? l * (1.0 + tint)
            : l * (1.0 - tint) + tint;
        newL = Math.Clamp(newL, 0.0, 1.0);

        HlsToRgb(h, newL, s, out double nr, out double ng, out double nb);
        return ToHexRgb(nr, ng, nb);
    }

    public static string ApplyLumModOff(string hex, double lumMod, double lumOff)
    {
        ParseHexRgb(hex, out double r, out double g, out double b);
        RgbToHls(r, g, b, out double h, out double l, out double s);

        double newL = Math.Clamp(l * lumMod + lumOff, 0.0, 1.0);
        HlsToRgb(h, newL, s, out double nr, out double ng, out double nb);
        return ToHexRgb(nr, ng, nb);
    }

    private static readonly string[] ExcelIndexedPalette =
    {
        "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
        "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
        "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
        "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
        "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
        "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
        "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
        "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"
    };

    public static string ResolveIndexedColor(uint index)
    {
        if (index < (uint)ExcelIndexedPalette.Length)
        {
            return ExcelIndexedPalette[index];
        }

        return index == 64 ? "000000" : "FFFFFF";
    }

    public static string NormalizeRgbHex(string? argbOrRgb)
    {
        if (string.IsNullOrWhiteSpace(argbOrRgb))
        {
            return string.Empty;
        }

        string clean = argbOrRgb.Trim().TrimStart('#');
        if (clean.Equals("auto", StringComparison.OrdinalIgnoreCase))
        {
            return string.Empty;
        }

        if (clean.Length == 8)
        {
            return clean.Substring(2).ToUpperInvariant();
        }

        if (clean.Length == 6)
        {
            return clean.ToUpperInvariant();
        }

        return string.Empty;
    }

    public static string ResolveWordHighlightColor(string? name)
    {
        return (name ?? string.Empty).ToLowerInvariant() switch
        {
            "yellow" => "FFFF00",
            "green" => "00FF00",
            "cyan" => "00FFFF",
            "magenta" => "FF00FF",
            "blue" => "0000FF",
            "red" => "FF0000",
            "darkblue" => "00008B",
            "darkcyan" => "008B8B",
            "darkgreen" => "006400",
            "darkmagenta" => "8B008B",
            "darkred" => "8B0000",
            "darkyellow" => "808000",
            "darkgray" => "A9A9A9",
            "lightgray" => "D3D3D3",
            "black" => "000000",
            _ => string.Empty
        };
    }

    private static void ParseHexRgb(string hex, out double r, out double g, out double b)
    {
        string clean = NormalizeRgbHex(hex);
        if (clean.Length != 6)
        {
            r = g = b = 0.0;
            return;
        }

        r = Convert.ToInt32(clean.Substring(0, 2), 16) / 255.0;
        g = Convert.ToInt32(clean.Substring(2, 2), 16) / 255.0;
        b = Convert.ToInt32(clean.Substring(4, 2), 16) / 255.0;
    }

    private static string ToHexRgb(double r, double g, double b)
    {
        int ir = Math.Clamp((int)Math.Round(r * 255.0), 0, 255);
        int ig = Math.Clamp((int)Math.Round(g * 255.0), 0, 255);
        int ib = Math.Clamp((int)Math.Round(b * 255.0), 0, 255);
        return $"{ir:X2}{ig:X2}{ib:X2}";
    }

    private static void RgbToHls(double r, double g, double b, out double h, out double l, out double s)
    {
        double max = Math.Max(r, Math.Max(g, b));
        double min = Math.Min(r, Math.Min(g, b));
        l = (max + min) / 2.0;

        if (Math.Abs(max - min) < 1e-9)
        {
            h = 0.0;
            s = 0.0;
            return;
        }

        double d = max - min;
        s = l > 0.5 ? d / (2.0 - max - min) : d / (max + min);

        if (Math.Abs(max - r) < 1e-9)
        {
            h = ((g - b) / d) + (g < b ? 6.0 : 0.0);
        }
        else if (Math.Abs(max - g) < 1e-9)
        {
            h = ((b - r) / d) + 2.0;
        }
        else
        {
            h = ((r - g) / d) + 4.0;
        }

        h /= 6.0;
    }

    private static void HlsToRgb(double h, double l, double s, out double r, out double g, out double b)
    {
        if (s < 1e-9)
        {
            r = g = b = l;
            return;
        }

        double q = l < 0.5 ? l * (1.0 + s) : l + s - l * s;
        double p = 2.0 * l - q;
        r = HueToRgb(p, q, h + 1.0 / 3.0);
        g = HueToRgb(p, q, h);
        b = HueToRgb(p, q, h - 1.0 / 3.0);
    }

    private static double HueToRgb(double p, double q, double t)
    {
        if (t < 0.0) t += 1.0;
        if (t > 1.0) t -= 1.0;
        if (t < 1.0 / 6.0) return p + (q - p) * 6.0 * t;
        if (t < 1.0 / 2.0) return q;
        if (t < 2.0 / 3.0) return p + (q - p) * (2.0 / 3.0 - t) * 6.0;
        return p;
    }
}
