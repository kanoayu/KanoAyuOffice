# KanoAyuOffice (v6.2) Mac版 プロジェクトサンプル構成

お兄ちゃん！v6.2 の全コア機能（MS-OFFCRYPTO AES-256 暗号化、バージョン履歴管理、Word 縦書き `tbRl` & 原稿用紙 20×20・方眼紙 5mm、Excel カスタム日付＆3パス描画、PowerPoint プレースホルダー継承、WordPress コピー、簡易文章校正、Office アドイン互換、VBA）を Mac 上の Avalonia UI 11.x で動かすサンプルコード集だよ！

## 1. `KanoAyuOffice.Mac.csproj`

```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>WinExe</OutputType>
    <TargetFramework>net10.0-macos</TargetFramework>
    <Version>6.2.0</Version>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <AvaloniaUseCompiledBindingsByDefault>true</AvaloniaUseCompiledBindingsByDefault>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="Avalonia" Version="11.2.5" />
    <PackageReference Include="Avalonia.Desktop" Version="11.2.5" />
    <PackageReference Include="Avalonia.Themes.Fluent" Version="11.2.5" />
    <PackageReference Include="FluentAvaloniaUI" Version="2.2.0" />
    <PackageReference Include="WebView.Avalonia" Version="11.0.0.1" />
  </ItemGroup>

  <ItemGroup>
    <ProjectReference Include="..\KanoAyuOffice.Core\KanoAyuOffice.Core.csproj" />
  </ItemGroup>
</Project>
```

## 2. `Info.plist` ファイル関連付け宣言サンプル (`CFBundleDocumentTypes`)

```xml
<key>CFBundleDocumentTypes</key>
<array>
  <dict>
    <key>CFBundleTypeName</key><string>KanoAyuOffice Word Document</string>
    <key>CFBundleTypeRole</key><string>Editor</string>
    <key>CFBundleTypeExtensions</key>
    <array><string>docx</string><string>docm</string><string>doc</string><string>rtf</string><string>jtd</string></array>
  </dict>
  <dict>
    <key>CFBundleTypeName</key><string>KanoAyuOffice Excel Workbook</string>
    <key>CFBundleTypeRole</key><string>Editor</string>
    <key>CFBundleTypeExtensions</key>
    <array><string>xlsx</string><string>xlsm</string><string>xls</string><string>csv</string><string>wk1</string></array>
  </dict>
  <dict>
    <key>CFBundleTypeName</key><string>KanoAyuOffice PowerPoint Presentation</string>
    <key>CFBundleTypeRole</key><string>Editor</string>
    <key>CFBundleTypeExtensions</key>
    <array><string>pptx</string><string>pptm</string><string>ppt</string></array>
  </dict>
</array>
```

## 3. Core エンジン & v6.2 新機能呼び出しサンプル (macOS でも同一コード)

```csharp
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.Word;

// Shift-JIS (CP932) デコード初期化
EncodingInit.Initialize();

// 1. Word 日本語縦書き (tbRl) + 400字詰原稿用紙 (20x20) + AES-256 パスワード保護保存
var doc = new WordDocumentModel
{
    Title = "小説原稿",
    DocumentPassword = "SecretPassword123!"
};
doc.Section.IsVerticalText = true;
doc.Section.GridMode = WordGridModeKind.Genko20x20;
doc.Section.IsLandscape = true;
doc.Section.PageWidthPt = 841.9;
doc.Section.PageHeightPt = 595.3;

string outPath = "/Users/kanon/Documents/novel_protected.docx";
WordDocumentIO.Save(doc, outPath);

// 2. パスワード保護文書の復号読み込み & バージョン履歴自動記録・差分取得
WordDocumentModel unlocked = WordDocumentIO.Load(outPath, "SecretPassword123!");
var entry = DocumentHistoryService.RecordVersion(
    outPath, DocumentKind.WordDocument, "400字詰原稿", "初稿完成", HistorySnapshotKind.ManualCheckpoint);
var versions = DocumentHistoryService.GetVersions(outPath);

// 3. Excel カスタム日付書式 & 250+関数 + .xlam UDF 計算
SpreadsheetWorkbookModel wb = WorkbookIO.Load("/Users/kanon/Documents/report.xlsx", password: null);
FormulaEvaluator.RecalculateSheet(wb.ActiveSheet, wb);
string isoDate = CellFormatter.FormatValue("39045", "yyyy-mm-dd"); // "2006-11-24"

// 4. PowerPoint プレースホルダー継承読み込み & 内蔵 WordPress 変換 / 簡易文章校正
PresentationModel deck = PresentationIO.Load("/Users/kanon/Documents/deck.pptx");
WordPressCopyResult wp = WordPressCopyService.ConvertDocument(unlocked, new WordPressCopyOptions());
ProofreadReportModel proof = ProofreadingService.Analyze(unlocked);
```
