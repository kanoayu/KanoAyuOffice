# KanoAyuOffice (v6.2) for Mac 移植プロジェクト概要

お兄ちゃん！v6.2（Word/Excel/PowerPoint リボン全面拡充、Word 日本語縦書き `tbRl` & 方眼紙・原稿用紙 20×20 モード、MS-OFFCRYPTO AES-256 パスワード保護、ドキュメント バージョン履歴管理、ファイル関連付け対応、実サンプル互換改善）に合わせて、Mac版 KanoAyuOffice の移植資料を v6.2 最新版に更新しておいたよ！

## 1. プロジェクト目標
Windows版（WPF / .NET 10）で完成させた「KanoAyuOffice (v6.2)」の文書・表計算・プレゼン I/O、`OfficeCryptoService` (AES-256 Agile / Standard)、`DocumentHistoryService`、縦書き・原稿用紙・方眼紙レイアウト、一太郎／Lotus 1-2-3 バイナリフィルタ、250+関数エンジン、VBA インタプリタ、内蔵 `WordPressCopyService`・`ProofreadingService`、および `OfficeManifestParser` / `OfficeAddinManager` を最大限再利用し、**macOS（Apple Silicon `osx-arm64` / Intel `osx-x64`）上でネイティブ動作する WPS2 相当マルチタブ Office スイート**を実現します。

## 2. フォルダ内ドキュメント一覧
- [ARCHITECTURE.md](file:///d:/Org_Apps/KanoAyuOffice/Mac/ARCHITECTURE.md)
  - v6.2 コア共有＆WPF→Avalonia 11.x + `WKWebView` + `LaunchServices` (`Info.plist`) アーキテクチャ設計書
- [MIGRATION_GUIDE.md](file:///d:/Org_Apps/KanoAyuOffice/Mac/MIGRATION_GUIDE.md)
  - `OfficeCryptoService` / `DocumentHistoryService` の即時流用、`LayoutEngine` 縦書き＆原稿用紙・方眼紙描画の Avalonia Skia 移植、`Info.plist` (`CFBundleDocumentTypes`) による macOS ファイル関連付け、および `NSPasteboard` / `WKWebView` 移行ガイド
- [MacProjectSample.md](file:///d:/Org_Apps/KanoAyuOffice/Mac/MacProjectSample.md)
  - Mac向け `csproj`、`Info.plist` 関連付け設定サンプル、v6.2 暗号化・履歴・縦書き原稿用紙・WP変換・校正の呼び出しサンプル

## 3. v6.2 が Mac へ移植しやすい理由
1. **暗号化・バージョン履歴・I/O・計算・WP変換・校正の 100% OS 非依存性**:
   - `OfficeCryptoService` (`System.Security.Cryptography` AES-256 / SHA-512 / HMAC-SHA512 + 純C# `Ole2CompoundFile`)、`DocumentHistoryService`、`WordDocumentIO` / `WorkbookIO` / `PresentationIO`、`CellFormatter`、`WordPressCopyService`、`ProofreadingService`、`OfficeManifestParser` はすべて **1行も書き換えずに macOS でそのまま動作**します。
2. **縦書き (`tbRl`) & 原稿用紙・方眼紙エンジンも座標計算が完全に共通**:
   - `LayoutEngine`（`LayoutVerticalFlow` / `LayoutGenkoYoshi` / `LayoutMultiColumn`）は文字セル座標・列ピッチ・魚尾中央余白を純C#で計算するため、Avalonia 側では `DrawingContext` に約物回転 (`Matrix.CreateRotation`) とマス目描画を写すだけで Windows 版と同一の縦書き原稿用紙・5mm方眼紙が再現できます。
3. **ファイル関連付けは macOS 標準の `Info.plist` (`CFBundleDocumentTypes`) で完結**:
   - Windows 版 `FileAssociationService` (`HKCU\Software\Classes`) の代わりに、Mac 版 `.app` バンドルの `Contents/Info.plist` に拡張子 UTI とアイコンを宣言し、`LSSetDefaultRoleHandlerForContentType` で関連付け可能です。
4. **MS Office アドイン互換 (`WKWebView`) & WordPress コピー (`NSPasteboard`)**:
   - `OfficeAddinBridge` の JSON RPC は共通利用でき、`WKWebView` + `WKScriptMessageHandler` および macOS `NSPasteboard` (`public.html`) へ簡単に接続できます。
