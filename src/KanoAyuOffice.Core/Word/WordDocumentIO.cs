using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.Core.Word;

public static class WordDocumentIO
{
    public static WordDocumentModel Load(string filePath, string? password = null)
    {
        if (!File.Exists(filePath))
        {
            return new WordDocumentModel();
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext is ".docx" or ".docm" or ".dotx")
        {
            byte[] raw = File.ReadAllBytes(filePath);
            if (OfficeCryptoService.IsOoxmlEncrypted(raw))
            {
                return LoadEncryptedDocx(raw, filePath, ext, password);
            }
        }

        return ext switch
        {
            ".doc" => new DocBinaryService().LoadDocument(filePath),
            ".rtf" => new RtfService().LoadDocument(filePath),
            ".jtd" or ".jtt" or ".jfw" or ".jsw" => new IchitaroFilter().LoadDocument(filePath),
            ".txt" => LoadPlainText(filePath),
            _ => new DocxService().LoadDocument(filePath)
        };
    }

    public static void Save(WordDocumentModel model, string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (!string.IsNullOrEmpty(model.DocumentPassword) && ext is ".docx" or ".docm" or ".dotx")
        {
            SaveEncryptedDocx(model, filePath, ext);
            return;
        }

        switch (ext)
        {
            case ".doc":
                new DocBinaryService().SaveDocument(model, filePath);
                break;
            case ".rtf":
                new RtfService().SaveDocument(model, filePath);
                break;
            case ".jtd" or ".jtt":
                new IchitaroFilter().SaveJtd(model, filePath);
                break;
            case ".txt":
                SavePlainText(model, filePath);
                break;
            default:
                new DocxService().SaveDocument(model, filePath);
                break;
        }
    }

    private static WordDocumentModel LoadEncryptedDocx(byte[] raw, string filePath, string ext, string? password)
    {
        byte[] plain = OfficeCryptoService.DecryptPackage(raw, password ?? string.Empty);
        string tmp = Path.Combine(Path.GetTempPath(), $"ka_dec_{Guid.NewGuid():N}{ext}");

        try
        {
            File.WriteAllBytes(tmp, plain);
            WordDocumentModel model = new DocxService().LoadDocument(tmp);
            model.Title = Path.GetFileNameWithoutExtension(filePath);
            model.DocumentPassword = password ?? string.Empty;
            return model;
        }
        finally
        {
            TryDeleteTemp(tmp);
        }
    }

    private static void SaveEncryptedDocx(WordDocumentModel model, string filePath, string ext)
    {
        string tmp = Path.Combine(Path.GetTempPath(), $"ka_enc_{Guid.NewGuid():N}{ext}");

        try
        {
            new DocxService().SaveDocument(model, tmp);
            byte[] plain = File.ReadAllBytes(tmp);
            byte[] encrypted = OfficeCryptoService.EncryptPackage(plain, model.DocumentPassword);
            File.WriteAllBytes(filePath, encrypted);
        }
        finally
        {
            TryDeleteTemp(tmp);
        }
    }

    private static void TryDeleteTemp(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch
        {
        }
    }

    private static WordDocumentModel LoadPlainText(string filePath)
    {
        var model = new WordDocumentModel { Title = Path.GetFileNameWithoutExtension(filePath) };
        string content = EncodingInit.DecodeAuto(File.ReadAllBytes(filePath));
        foreach (string line in content.Replace("\r\n", "\n").Split('\n'))
        {
            var p = new WordParagraphModel();
            p.Runs.Add(new WordRunModel { Text = line, FontFamily = "Yu Gothic UI", FontSizePt = 10.5 });
            model.Paragraphs.Add(p);
            model.Blocks.Add(p);
        }

        return model;
    }

    private static void SavePlainText(WordDocumentModel model, string filePath)
    {
        var sb = new StringBuilder();
        foreach (var blk in model.Blocks)
        {
            if (blk is WordParagraphModel p) sb.AppendLine(p.FullText);
            else if (blk is WordTableModel t)
            {
                foreach (var r in t.Rows) sb.AppendLine(string.Join("\t", r.Select(c => c.Text)));
            }
        }

        File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
    }
}
