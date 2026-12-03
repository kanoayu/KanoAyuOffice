; KanoAyuOffice v6.2.0 Inno Setup Installer Script
[Setup]
AppId={{9E54E7F1-4B28-4C3B-9C10-7A8D2F1C6200}}
AppName=KanoAyuOffice
AppVersion=6.2.0
AppVerName=KanoAyuOffice v6.2
AppPublisher=KanoAyu
DefaultDirName={autopf}\KanoAyuOffice
DefaultGroupName=かのあゆTools
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableProgramGroupPage=yes
LicenseFile=d:\Org_Apps\KanoAyuOffice\LICENSE
SetupIconFile=d:\Org_Apps\KanoAyuOffice\src\KanoAyuOffice.App\Resources\app.ico
OutputDir=d:\Org_Apps\KanoAyuOffice\installer
OutputBaseFilename=KanoAyuOffice_v6.2_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequiredOverridesAllowed=dialog
ChangesAssociations=yes

[Languages]
Name: "japanese"; MessagesFile: "compiler:Languages\Japanese.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "デスクトップに KanoAyuOffice Suite のショートカットを作成する"; GroupDescription: "追加アイコン:"; Flags: unchecked
Name: "assocdocx"; Description: "Word 文書 (.docx) を KanoAyuOffice に関連付ける"; GroupDescription: "ファイル関連付け (現在のユーザー):"; Flags: unchecked
Name: "assocxlsx"; Description: "Excel ブック (.xlsx) を KanoAyuOffice に関連付ける"; GroupDescription: "ファイル関連付け (現在のユーザー):"; Flags: unchecked
Name: "assocpptx"; Description: "PowerPoint プレゼンテーション (.pptx) を KanoAyuOffice に関連付ける"; GroupDescription: "ファイル関連付け (現在のユーザー):"; Flags: unchecked

[Files]
Source: "d:\Org_Apps\KanoAyuOffice\publish_out\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\KanoAyuOffice Suite"; Filename: "{app}\KanoAyuOffice.App.exe"
Name: "{group}\KanoAyu Word"; Filename: "{app}\KanoAyuOffice.Writer.exe"
Name: "{group}\KanoAyu Excel"; Filename: "{app}\KanoAyuOffice.Calc.exe"
Name: "{group}\KanoAyu PowerPoint"; Filename: "{app}\KanoAyuOffice.Slide.exe"
Name: "{autodesktop}\KanoAyuOffice Suite"; Filename: "{app}\KanoAyuOffice.App.exe"; Tasks: desktopicon

[Registry]
Root: HKCU; Subkey: "Software\Classes\.docx"; ValueType: string; ValueName: ""; ValueData: "KanoAyuOffice.Docx"; Flags: uninsdeletevalue; Tasks: assocdocx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Docx"; ValueType: string; ValueName: ""; ValueData: "KanoAyu Word Document"; Flags: uninsdeletekey; Tasks: assocdocx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Docx\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\KanoAyuOffice.Writer.exe,0"; Tasks: assocdocx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Docx\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\KanoAyuOffice.App.exe"" ""%1"""; Tasks: assocdocx

Root: HKCU; Subkey: "Software\Classes\.xlsx"; ValueType: string; ValueName: ""; ValueData: "KanoAyuOffice.Xlsx"; Flags: uninsdeletevalue; Tasks: assocxlsx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Xlsx"; ValueType: string; ValueName: ""; ValueData: "KanoAyu Excel Workbook"; Flags: uninsdeletekey; Tasks: assocxlsx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Xlsx\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\KanoAyuOffice.Calc.exe,0"; Tasks: assocxlsx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Xlsx\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\KanoAyuOffice.App.exe"" ""%1"""; Tasks: assocxlsx

Root: HKCU; Subkey: "Software\Classes\.pptx"; ValueType: string; ValueName: ""; ValueData: "KanoAyuOffice.Pptx"; Flags: uninsdeletevalue; Tasks: assocpptx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Pptx"; ValueType: string; ValueName: ""; ValueData: "KanoAyu PowerPoint Presentation"; Flags: uninsdeletekey; Tasks: assocpptx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Pptx\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\KanoAyuOffice.Slide.exe,0"; Tasks: assocpptx
Root: HKCU; Subkey: "Software\Classes\KanoAyuOffice.Pptx\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\KanoAyuOffice.App.exe"" ""%1"""; Tasks: assocpptx

[Run]
Filename: "{app}\KanoAyuOffice.App.exe"; Description: "KanoAyuOffice Suite を起動する"; Flags: nowait postinstall skipifsilent