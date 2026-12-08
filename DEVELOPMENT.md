# 開発者向けガイド (OOXML Font Cleaner)

本ドキュメントでは、**OOXML Font Cleaner** のプロジェクト構成、ビルド・テスト手順、および技術設計について説明します。一般ユーザー向けの利用方法は [README.md](README.md) をご覧ください。

---

## プロジェクト構成

```text
OOXML-Font-Cleaner/
├── .github/
│   └── workflows/
│       └── ci.yml                       # GitHub Actions (ビルド・テスト・成果物アップロード)
├── src/
│   ├── OoxmlFontCleaner.Core/           # OOXML 解析・フォント使用判定・安全削除ロジック (net48;net8.0)
│   │   ├── Models/
│   │   │   ├── DocumentFormat.cs        # 拡張子判定 (Word / Excel / PowerPoint)
│   │   │   ├── EmbeddedFontInfo.cs      # フォント情報・使用状況・削除推奨判定モデル
│   │   │   └── DocumentInspectionResult.cs
│   │   └── Services/
│   │       ├── OoxmlXmlHelper.cs        # OOXML 名前空間・ZIP パス解決・UTF-8(BOMなし) XML 入出力
│   │       ├── FontUsageScanner.cs      # DOCX / XLSX / PPTX の本文・スタイル・テーマ走査
│   │       ├── StandardFontsCatalog.cs  # Windows 11 (25H2) / MS-Office 同梱フォント判定カタログ
│   │       ├── OoxmlFontAnalyzer.cs     # 埋め込みフォント・サイズ・孤立ファイル解析
│   │       └── OoxmlFontCleanerService.cs # フォント削除・XML 整合性更新・バックアップ・更新日時維持
│   └── OoxmlFontCleaner.WinForms/       # WinForms UI アプリ (.NET Framework 4.8)
│       ├── OoxmlFontCleaner.WinForms.csproj # Core の .cs を直接リンクコンパイル（単一 EXE 化）
│       ├── app.ico                      # マルチサイズアイコン (16px〜256px)
│       ├── app.manifest                 # ComCtl32 v6 + PerMonitorV2 + Windows 10/11 互換宣言
│       ├── Program.cs                   # エントリポイント（DPI 設定・ドロップ起動引数処理）
│       ├── MainForm.Designer.cs         # UI レイアウト（OS 標準フォント・色・TableLayoutPanel 構成）
│       └── MainForm.cs                  # D&D・非同期解析/削除・DPI スケーリング・Esc 終了
├── tests/
│   └── OoxmlFontCleaner.Tests/          # xUnit 自動テスト (net8.0)
│       ├── TestDocumentBuilder.cs       # テスト用 DOCX / XLSX / PPTX 動的生成
│       ├── DocxFontCleanerTests.cs
│       ├── PptxFontCleanerTests.cs
│       ├── XlsxAndFormatTests.cs
│       └── StandardFontsCatalogTests.cs
├── LICENSE
├── OoxmlFontCleaner.sln
├── README.md
└── DEVELOPMENT.md
```

---

## ビルド方法

### 必要な環境

- Windows 10 / Windows 11
- Visual Studio 2022 または .NET SDK（.NET Framework 4.8 ターゲットパック / `Microsoft.NETFramework.ReferenceAssemblies` は NuGet 経由で自動取得）

### Visual Studio 2022

1. `OoxmlFontCleaner.sln` を開きます。
2. 構成を **Release** にして `OoxmlFontCleaner.WinForms` をビルドします。
3. 出力先: `src/OoxmlFontCleaner.WinForms/bin/Release/net48/OOXML-Font-Cleaner.exe`

### .NET CLI

```powershell
dotnet build OoxmlFontCleaner.sln -c Release
```

- `OoxmlFontCleaner.WinForms.csproj` は `OoxmlFontCleaner.Core` の `Models/*.cs` と `Services/*.cs` を `<Compile Include="..." Link="..." />` で直接取り込んでいるため、外部 DLL や `OoxmlFontCleaner.Core.dll` を同梱しない**単一実行ファイル**として出力されます。
- `<GenerateSupportedRuntime>false</GenerateSupportedRuntime>` を指定しているため、`.exe.config` は生成されません。

---

## テスト方法

```powershell
dotnet test OoxmlFontCleaner.sln -c Release --no-build
```

> ※ ローカル環境に .NET 8.0 ランタイムがインストールされておらず、.NET 9 / .NET 10 などの新しいランタイムのみが導入されている場合は、以下のようにロールフォワードを有効にして実行してください。
> ```powershell
> $env:DOTNET_ROLL_FORWARD="Major"
> dotnet test OoxmlFontCleaner.sln -c Release --no-build
> ```

---

## 技術仕様メモ

### OOXML 整合性維持 (`OoxmlFontCleanerService`)

- **共有パーツ保護**: 残すフォントが `r:id` や ZIP エントリパスを共有している場合、そのパーツは削除対象から除外します。
- **Word (`.docx` 等)**:
  - `word/fontTable.xml` から `<w:embedRegular>` / `<w:embedBold>` / `<w:embedItalic>` / `<w:embedBoldItalic>` を削除します（`<w:font>` メタデータは維持）。
  - `word/_rels/fontTable.xml.rels` と `[Content_Types].xml` の `<Override>` を更新します。
  - 全埋め込みフォントを削除した場合は、`word/settings.xml` の `<w:embedTrueTypeFonts>` / `<w:embedSystemFonts>` / `<w:saveSubsetFonts>` も削除し、Word での再埋め込みを防ぎます。
- **Excel (`.xlsx` 等)**:
  - 非標準・サードパーティ製ツール等による `xl/_rels/workbook.xml.rels` のフォントリレーションシップや `xl/fonts/` 配下の孤立ファイルを対象とし、`[Content_Types].xml` の `<Override>` と合わせて更新します。
- **PowerPoint (`.pptx` 等)**:
  - `ppt/presentation.xml` の該当 `<p:embeddedFont>` を削除します（空になった場合は `<p:embeddedFontLst>` および `embedTrueTypeFonts` 属性も削除）。
  - `ppt/_rels/presentation.xml.rels` と `[Content_Types].xml` の `<Override>` を更新します。
- **安全な上書きとバックアップ**:
  - 一時ファイル（`*.cleaning.<guid>.tmp`）へ ZIP を再構築してから `File.Replace` でアトミックに置換します。
  - バックアップは `元ファイル名.bak.拡張子`（重複時は `.bak1`, `.bak2`...）として作成し、元の拡張子を維持します。
  - オプション有効時は置換後に `File.SetLastWriteTimeUtc` で元ファイルの更新日時のみを復元します。

### Per-Monitor V2 High DPI 対応（単一 EXE 構成）

.NET Framework 4.8 WinForms を `.exe.config` なしの単一 EXE で動作させつつ Per-Monitor V2 DPI スケーリングを正常に機能させるため、以下の 3 層で制御しています。

1. **`app.manifest`**: `PerMonitorV2, PerMonitor`、Windows 10/11 互換宣言、および `Microsoft.Windows.Common-Controls` v6.0.0.0（`ListViewGroup` 表示に必須）を埋め込み。
2. **`Program.cs` (`ConfigurePerMonitorV2Dpi`)**: WinForms 初期化前に `SetProcessDpiAwarenessContext(-4)` / `SetThreadDpiAwarenessContext(-4)` を呼び出し、さらに `System.Windows.Forms.ConfigurationOptions` と `DpiHelper` のフラグを初期化。
3. **`MainForm.cs`**: `WM_DPICHANGED` 処理完了後の `WndProc` で `GraphicsUnit.Pixel` ベース（`baseFont.SizeInPoints * dpi / 72.0f`）のフォントを生成して適用し、プライマリディスプレイのシステム DPI に引きずられないよう `HFONT` を再構築しています。
