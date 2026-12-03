# KanoAyuOffice v6.2

Windows 向けネイティブ (.NET 10 / WPF) 統合オフィススイートです。  
マルチタブ統合ランチャー (`KanoAyuOffice.App`) と、単体起動可能な **Word / Excel / PowerPoint** アプリケーションで構成されています。

## 主な機能 (v6.2)

- **Word (`KanoAyuOffice.Writer`)**
  - `.docx` / `.docm` / `.dotx` / `.doc` / `.rtf` / 一太郎 (`.jtd` / `.jfw`) / HTML / TXT 入出力
  - 日本語 **縦書き (`tbRl`)** サポート（縦書き約物・括弧・長音符・小書き仮名配置、`docx` ラウンドトリップ）
  - **方眼紙モード (5mm / 10mm)** ＆ **原稿用紙モード (400字詰 20×20 魚尾付き / 200字詰 20×10)**
  - ページ段組み・斜め透かし・ページ罫線・背景色・文字数カウント・検索/置換・WordArt
  - 標準内蔵「**WordPress用にコピー**」（Clean HTML / Markdown / CF_HTML）＆「**簡易文章校正 (F7)**」
- **Excel (`KanoAyuOffice.Calc`)**
  - `.xlsx` / `.xlsm` / `.xltx` / `.xls` / Lotus 1-2-3 (`.wk1`/`.wk3`/`.123`) / `.csv` 入出力
  - 250+ 関数・動的配列スピル (`XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `LET`, `LAMBDA` 等)・ピボットテーブル
  - DrawingML 図形・グループ図形・非表示行列・改ページプレビュー (`_xlnm.Print_Area`)・オートフィルター・カラースケール・数式表示モード
- **PowerPoint (`KanoAyuOffice.Slide`)**
  - `.pptx` / `.pptm` / `.potx` / `.ppt` 入出力
  - スライドマスター・プレースホルダー継承・スライド一覧/ノート/閲覧/スライドショー切替・図形/画像配置・発表者ノート
- **共通エンタープライズ＆互換機能**
  - **パスワード付きドキュメント (MS-OFFCRYPTO)**: Agile Encryption v4.4 (AES-256-CBC / SHA-512 / HMAC-SHA512) 暗号化・復号、Standard Encryption v2.2–4.2 復号、`.xls` BIFF8 暗号化対応
  - **ドキュメント履歴管理**: 保存時自動スナップショット＆手動バージョン作成・差分サマリー・プレビュー・復元時自動バックアップ
  - **Windows ファイル関連付け**: ユーザー単位 (`HKCU\Software\Classes`) での拡張子関連付け・解除 UI（統合スイート / 単体アプリ選択可）
  - **VBA エンジン & Office アドイン互換**: 高互換 VBA インタプリタ・`.xlam` UDF・WebView2 `Office.js` アドイン実行ブリッジ

## プロジェクト構成

```text
KanoAyuOffice/
├── src/
│   ├── KanoAyuOffice.Core/    # ドキュメントモデル・OOXML/BIFF/OLE2/暗号化・数式・VBA・履歴・関連付け
│   ├── KanoAyuOffice.UI/      # 共通 Fluent UI ワークスペース・リボン・ダイアログ・キャンバス
│   ├── KanoAyuOffice.App/     # マルチタブ統合オフィススイート
│   ├── KanoAyuOffice.Writer/  # 単体 Word アプリ
│   ├── KanoAyuOffice.Calc/    # 単体 Excel アプリ
│   └── KanoAyuOffice.Slide/   # 単体 PowerPoint アプリ
├── tests/
│   └── KanoAyuOffice.Tests/   # 全10カテゴリ自動テストスイート (STA WPF UI 検証含む)
├── installer/                 # Inno Setup インストーラースクリプト (.iss)
├── Mac/                       # macOS 移植向け設計・アーキテクチャ資料
├── LICENSE                    # MIT License
└── THIRD_PARTY_NOTICES.txt    # サードパーティ OSS ライセンス表記
```

## ビルド・テスト方法

### 要件
- Windows 10 / 11 (x64)
- .NET 10 SDK (`net10.0-windows`)
- Microsoft Edge WebView2 Runtime（Office アドイン表示用）

### ビルド＆自動テスト実行
```powershell
dotnet build KanoAyuOffice.slnx -c Release
dotnet run --project tests/KanoAyuOffice.Tests/KanoAyuOffice.Tests.csproj -c Release
```

## ライセンス

- 本リポジトリの独自ソースコードおよびアセットは **MIT License** の下で公開されています（[LICENSE](LICENSE) 参照）。
- 依存するサードパーティライブラリの著作権およびライセンス表記は [THIRD_PARTY_NOTICES.txt](THIRD_PARTY_NOTICES.txt) を参照してください。
