using System;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.UI.Workspaces;

public interface IDocumentWorkspace
{
    DocumentKind Kind { get; }
    string DocumentTitle { get; }
    string CurrentFilePath { get; }
    bool IsModified { get; }

    event EventHandler? StateChanged;
    event EventHandler<string>? RequestOpenFile;

    bool LoadFile(string filePath);
    bool Save();
    bool SaveAs();
    bool ConfirmClose();
    void NewDocument();
}
