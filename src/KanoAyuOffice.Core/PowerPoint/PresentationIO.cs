using System.IO;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.Core.PowerPoint;

public static class PresentationIO
{
    public static PresentationModel Load(string filePath, string? password = null)
    {
        if (!File.Exists(filePath))
        {
            return new PresentationModel();
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext is ".pptx" or ".pptm" or ".potx")
        {
            byte[] raw = File.ReadAllBytes(filePath);
            if (OfficeCryptoService.IsOoxmlEncrypted(raw))
            {
                return LoadEncryptedPptx(raw, filePath, ext, password);
            }
        }

        return ext == ".ppt"
            ? new PptBinaryService().LoadPresentation(filePath)
            : new PptxService().LoadPresentation(filePath);
    }

    public static void Save(PresentationModel model, string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (!string.IsNullOrEmpty(model.DocumentPassword) && ext is ".pptx" or ".pptm" or ".potx")
        {
            SaveEncryptedPptx(model, filePath, ext);
            return;
        }

        if (ext == ".ppt")
        {
            new PptBinaryService().SavePresentation(model, filePath);
            return;
        }

        new PptxService().SavePresentation(model, filePath);
    }

    private static PresentationModel LoadEncryptedPptx(byte[] raw, string filePath, string ext, string? password)
    {
        byte[] plain = OfficeCryptoService.DecryptPackage(raw, password ?? string.Empty);
        string tmp = Path.Combine(Path.GetTempPath(), $"ka_dec_{Guid.NewGuid():N}{ext}");

        try
        {
            File.WriteAllBytes(tmp, plain);
            PresentationModel model = new PptxService().LoadPresentation(tmp);
            model.Title = Path.GetFileNameWithoutExtension(filePath);
            model.DocumentPassword = password ?? string.Empty;
            return model;
        }
        finally
        {
            TryDeleteTemp(tmp);
        }
    }

    private static void SaveEncryptedPptx(PresentationModel model, string filePath, string ext)
    {
        string tmp = Path.Combine(Path.GetTempPath(), $"ka_enc_{Guid.NewGuid():N}{ext}");

        try
        {
            new PptxService().SavePresentation(model, tmp);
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
}
