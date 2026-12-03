using System.Text;

namespace KanoAyuOffice.Core.Common;

public static class EncodingInit
{
    private static bool _initialized;

    static EncodingInit()
    {
        Initialize();
    }

    public static void Initialize()
    {
        if (_initialized)
        {
            return;
        }

        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        _initialized = true;
    }

    public static Encoding GetCp932()
    {
        Initialize();
        return Encoding.GetEncoding(932);
    }

    public static Encoding GetCp1252()
    {
        Initialize();
        return Encoding.GetEncoding(1252);
    }

    public static Encoding GetEucJp()
    {
        Initialize();
        return Encoding.GetEncoding(51932);
    }

    public static Encoding GetCodePage(int codePage)
    {
        Initialize();
        if (codePage <= 0)
        {
            return GetCp932();
        }

        try
        {
            return Encoding.GetEncoding(codePage);
        }
        catch
        {
            return GetCp932();
        }
    }

    public static string DecodeAuto(byte[] data)
    {
        if (data == null || data.Length == 0)
        {
            return string.Empty;
        }

        Initialize();

        if (data.Length >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF)
        {
            return Encoding.UTF8.GetString(data, 3, data.Length - 3);
        }

        if (data.Length >= 2 && data[0] == 0xFF && data[1] == 0xFE)
        {
            return Encoding.Unicode.GetString(data, 2, data.Length - 2);
        }

        try
        {
            var utf8Strict = new UTF8Encoding(false, true);
            return utf8Strict.GetString(data);
        }
        catch
        {
            return GetCp932().GetString(data);
        }
    }
}
