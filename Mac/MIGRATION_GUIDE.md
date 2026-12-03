# WPF (v6.2) から Avalonia UI (Mac版) への移行手順ガイド

お兄ちゃん！v6.2 で追加した「パスワード保護 (MS-OFFCRYPTO)」「バージョン履歴管理」「ファイル関連付け」「Word 縦書き (`tbRl`) & 原稿用紙・方眼紙モード」「Word/Excel/PowerPoint 拡充リボン」「Excel カスタム日付＆PPT プレースホルダー互換」を macOS 上で動かす移行ガイドだよ！

---

## 1. 開発環境の準備 (macOS)
- **.NET SDK**: .NET 10 SDK (`osx-arm64` または `osx-x64`)
- **IDE**: JetBrains Rider または Visual Studio Code + C# Dev Kit
- **Avalonia テンプレート**: `dotnet new install Avalonia.Templates`

---

## 2. Core のマルチターゲット化 (`KanoAyuOffice.Core`)

`KanoAyuOffice.Core` を `<TargetFrameworks>net10.0;net10.0-windows</TargetFrameworks>` へ拡張する際、OS 分岐が必要なのは次の **3箇所のみ** です：
1. `Core/Word/Layout/LayoutEngine.cs` の `FormattedText` 計測 → `ITextMeasurer` インターフェース化。
2. `Core/Common/FileAssociationService.cs` → `[SupportedOSPlatform("windows")]` のため macOS では `Info.plist` (`CFBundleDocumentTypes`) と `LaunchServices` を使用。
3. `Core/Addins/OfficeAddinManager.cs` の `DiscoverMicrosoftOfficeAddins()` → `OperatingSystem.IsMacOS()` で以下を走査：
   - `~/Library/Containers/com.microsoft.{Word,Excel,Powerpoint}/Data/Documents/wef/`
   - `~/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Add-Ins.localized/`

※ `OfficeCryptoService` (AES-256 Agile / Standard)、`DocumentHistoryService`、`CellFormatter`、`DocxService` (`tbRl`/`docGrid`)、`PptxService`、`WordPressCopyService`、`ProofreadingService` は **完全 OS 非依存でそのままコンパイル・動作します**。

---

## 3. UI・機能別 対照表 (v6.2 WPF vs macOS Avalonia 11.x)

| 機能 (v6.2) | Windows版 (WPF) | Mac版 (Avalonia 11.x + AppKit) |
|---|---|---|
| パスワード保護 (`OfficeCryptoService`) | `PasswordDialog` + `WordDocumentIO`/`WorkbookIO`/`PresentationIO` | **Core 無変更**。`PasswordDialog` のみ AXAML 化 (`RevealPassword` 付き `TextBox`) |
| バージョン履歴 (`DocumentHistoryService`) | `VersionHistoryDialog` (`%APPDATA%\KanoAyuOffice\history\`) | **Core 無変更**（自動で `~/Library/Application Support/KanoAyuOffice/history/` に保存） |
| ファイル関連付け | `FileAssociationService` (`HKCU\Software\Classes`) | `KanoAyuOffice.app/Contents/Info.plist` に `CFBundleDocumentTypes` 定義＋`NSApplication.OpenUrls` 受信 |
| Word 縦書き (`tbRl`) & 原稿用紙・方眼紙 | `DocumentPageCanvas.DrawVerticalRun` / `DrawGenkoYoshiGrid` | Avalonia `DrawingContext.PushTransform(Matrix.CreateRotation(...))` で 1:1 移植。日本語フォントは `Hiragino Mincho ProN` を既定にマップ |
| Word/Excel/PPT 拡充リボン | `TabControl` + `ScrollViewer` 水平リボン | Avalonia `TabControl` + `ScrollViewer`（ショートカットは `Ctrl` → `⌘` `KeyModifiers.Meta`） |
| Excel 3パス描画・数式表示・フィルター | `SpreadsheetGridControl` (`ShowFormulas`, `AutoFilterRange`) | Avalonia `Control.Render(DrawingContext)` へ 1:1 移植 |
| WordPress コピー / 簡易文章校正 | `WordPressCopyPane` (`CF_HTML`) / `ProofreadPane` (`F7`) | Core 無変更。WP コピーは `NSPasteboard` (`public.html` + `public.utf8-plain-text`) |
| Office Web アドインホスト | `Microsoft.Web.WebView2` (`OfficeAddinHostPane`) | `WKWebView` + `WKURLSchemeHandler` + `WKScriptMessageHandler` (`Office.js` シム・JSON RPC 共通) |

---

## 4. macOS 固有の実装ポイント

### ① 縦書きフォントと約物レンダリング (Skia / CoreText)
- Windows の `Yu Mincho` / `MS Mincho` は macOS では **`Hiragino Mincho ProN`**、`Yu Gothic UI` / `Meiryo` は **`Hiragino Sans`** へフォールバックマップします。
- `DocumentPageCanvas.MapVerticalChar`（`「`→`﹁` 等）と `ShouldRotateInVertical`（`ー`/`〜`/ASCII を +90° 回転）は Avalonia の `DrawingContext.PushTransform` でも同一の座標式で美しく描画されます。

### ② Finder ダブルクリック関連付け (`OpenUrls` / `Info.plist`)
- macOS では Finder から関連付けファイルを開くと引数ではなく AppleEvent (`application:openURLs:`) が届きます。Avalonia の `IActivatableLifetime.Activated` (`FileActivatedEventArgs`) を購読し、パスワード保護ファイル時は `PasswordDialog` を開くだけで Windows 版と完全に同じ体験になります。

### ③ Mac アプリバンドル (`.app`) ビルドコマンド
```bash
dotnet publish src/KanoAyuOffice.Mac/KanoAyuOffice.Mac.csproj \
  -c Release -r osx-arm64 --self-contained true -p:PublishSingleFile=false
```
