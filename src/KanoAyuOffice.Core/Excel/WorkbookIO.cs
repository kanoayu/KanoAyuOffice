using System.IO;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.Core.Excel;

public static class WorkbookIO
{
    public static SpreadsheetWorkbookModel Load(string filePath, string? password = null)
    {
        if (!File.Exists(filePath))
        {
            return new SpreadsheetWorkbookModel();
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext is ".xlsx" or ".xlsm" or ".xltx")
        {
            byte[] raw = File.ReadAllBytes(filePath);
            if (OfficeCryptoService.IsOoxmlEncrypted(raw))
            {
                return LoadEncryptedXlsx(raw, ext, password);
            }
        }

        return ext switch
        {
            ".xls" => new XlsBinaryService().LoadWorkbook(filePath, password),
            ".wk1" or ".wk3" or ".wk4" or ".123" or ".wks" => new Lotus123Filter().LoadWorkbook(filePath),
            ".csv" => new CsvService().LoadWorkbook(filePath, ','),
            ".tsv" => new CsvService().LoadWorkbook(filePath, '\t'),
            _ => new XlsxService().LoadWorkbook(filePath)
        };
    }

    public static void Save(SpreadsheetWorkbookModel model, string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (!string.IsNullOrEmpty(model.DocumentPassword) && ext is ".xlsx" or ".xlsm" or ".xltx")
        {
            SaveEncryptedXlsx(model, filePath, ext);
            return;
        }

        switch (ext)
        {
            case ".xls":
                new XlsBinaryService().SaveWorkbook(model, filePath);
                break;
            case ".wk1":
                new Lotus123Filter().SaveWk1(model, filePath);
                break;
            case ".csv":
                new CsvService().SaveWorkbook(model, filePath, ',');
                break;
            case ".tsv":
                new CsvService().SaveWorkbook(model, filePath, '\t');
                break;
            default:
                new XlsxService().SaveWorkbook(model, filePath);
                break;
        }
    }

    private static SpreadsheetWorkbookModel LoadEncryptedXlsx(byte[] raw, string ext, string? password)
    {
        byte[] plain = OfficeCryptoService.DecryptPackage(raw, password ?? string.Empty);
        string tmp = Path.Combine(Path.GetTempPath(), $"ka_dec_{Guid.NewGuid():N}{ext}");

        try
        {
            File.WriteAllBytes(tmp, plain);
            SpreadsheetWorkbookModel model = new XlsxService().LoadWorkbook(tmp);
            model.DocumentPassword = password ?? string.Empty;
            return model;
        }
        finally
        {
            TryDeleteTemp(tmp);
        }
    }

    private static void SaveEncryptedXlsx(SpreadsheetWorkbookModel model, string filePath, string ext)
    {
        string tmp = Path.Combine(Path.GetTempPath(), $"ka_enc_{Guid.NewGuid():N}{ext}");

        try
        {
            new XlsxService().SaveWorkbook(model, tmp);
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
