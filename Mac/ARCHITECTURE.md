# KanoAyuOffice (v6.2) for Mac アーキテクチャ設計書

## 1. v6.2 全体アーキテクチャ図

```
+---------------------------------------------------------------------------------+
|                         UI / Suite Layer (プラットフォーム固有)                   |
|                                                                                 |
|  [Windows版 (v6.2 Release)]               [Mac版 (Avalonia UI 11.x 移植)]       |
|   WPF (.NET 10.0-windows)                  Avalonia UI 11.2+ (.NET 10.0)        |
|   - KanoAyuOffice.App (WPS2タブ統合ハブ)   - FluentAvalonia / TabStrip統合ハブ  |
|   - KanoAyuOffice.UI:                      - KanoAyuOffice.Mac.UI:              |
|     * DocumentPageCanvas (縦書き/原稿用紙/方眼) * DocumentPageCanvas (Skia描画) |
|     * SpreadsheetGridControl (3パス+図形+数式)  * SpreadsheetGridControl (Skia) |
|     * Password / VersionHistory / Assoc Dlg    * 各種 Avalonia Dialog (AXAML)  |
|     * WordPressCopyPane / ProofreadPane        * NSPasteboard / ProofreadPane   |
|     * OfficeAddinHostPane (WebView2+RPC)       * OfficeAddinHostPane (WKWebView)|
+---------------------------------------------------------------------------------+
                                        │
                                        ▼ (ITextMeasurer・OS関連付け・Office探索のみ抽象化)
+---------------------------------------------------------------------------------+
|                      KanoAyuOffice.Core (.NET 10 / 共通コア)                    |
|                                                                                 |
|  ┌──────────────────────┐  ┌──────────────────────┐  ┌──────────────────────┐   |
|  │ Common & Security    │  │ Word Module          │  │ Excel Module         │   |
|  │ - OfficeCryptoService│  │ - DocxService (tbRl/ │  │ - XlsxService        │   |
|  │   (MS-OFFCRYPTO AES) │  │   docGrid/Watermark) │  │ - XlsBinaryService   │   |
|  │ - DocumentHistorySvc │  │ - IchitaroFilter     │  │   (BIFF8暗号化含む)  │   |
|  │ - FileAssociationSvc │  │ - WordPressCopySvc   │  │ - Lotus123Filter     │   |
|  │   (#if WINDOWS)      │  │ - ProofreadingSvc    │  │ - FormulaEvaluator   │   |
|  │ - OfficeAddinManager │  │ - LayoutEngine       │  │   (250+関数/.xlamUDF)│   |
|  └──────────────────────┘  │   (縦書き/原稿用紙)  │  │ - CellFormatter      │   |
|  ┌──────────────────────┐  └──────────────────────┘  │   (全カスタム日付)   │   |
|  │ PowerPoint Module    │  ┌──────────────────────┐  └──────────────────────┘   |
|  │ - PptxService (PH継承│  │ VBA Engine (MS-OVBA) │                             |
|  │   /斜体下線) & .ppt  │  │ - VbaInterpreter/UDF │  ※ OpenXML 3.5.1 / NPOI 2.8 |
|  └──────────────────────┘  └──────────────────────┘                             |
+---------------------------------------------------------------------------------+
```

## 2. Core 共有とプラットフォーム差分一覧 (v6.2)

| モジュール / 機能 | v6.2 Windows 現状 | Mac 対応方針 |
|---|---|---|
| `OfficeCryptoService` (パスワード暗号化/復号) | `.NET 10 System.Security.Cryptography` + 純C# `Ole2CompoundFile` | **無変更でそのまま動作** (AES-256 Agile / Standard / BIFF8) |
| `DocumentHistoryService` (バージョン履歴) | `%APPDATA%\KanoAyuOffice\history\` (`SpecialFolder.ApplicationData`) | **無変更でそのまま動作** (`~/Library/Application Support/KanoAyuOffice/history/`) |
| `FileAssociationService` (ファイル関連付け) | `HKCU\Software\Classes` + `SHChangeNotify` (`#if WINDOWS`) | macOS `Info.plist` (`CFBundleDocumentTypes` / `UTImportedTypeDeclarations`) + `LaunchServices` |
| Word 縦書き (`tbRl`) & 原稿用紙・方眼紙 | `DocxService` + `LayoutEngine` + `DocumentPageCanvas` | `DocxService` & 座標計算は共通。Skia `DrawingContext.PushTransform` で `ー`/英数字90°回転と魚尾罫線を描画 |
| `Core.Word / Excel / PPT` I/O・数式・VBA | OpenXML 3.5.1 / NPOI 2.8.1 / 純C# エンジン (`CellFormatter`・`PptxService` PH継承) | **無変更でそのまま動作** |
| `WordPressCopyService` / `ProofreadingService` | 純C# 変換＆10系統校正エンジン | **無変更でそのまま動作**（クリップボードのみ `NSPasteboard`） |
| `OfficeAddinHostPane` Web アドイン実行 | `Microsoft.Web.WebView2` | macOS ネイティブ `WKWebView` + `WKScriptMessageHandler` (`Office.js` シム・JSON RPC 共通) |
| `LayoutEngine` テキスト計測 | `System.Windows.Media.FormattedText` | `ITextMeasurer` インターフェース経由で `Avalonia.Media.FormattedText` を注入 |
