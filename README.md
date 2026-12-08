# OOXML Font Cleaner

Google Workspace（Google ドキュメント / Google スライド）等からエクスポートした Word (`.docx`) や PowerPoint (`.pptx`) ファイルは、日本語フォントなどが丸ごと埋め込まれることでファイルサイズが数 MB〜数十 MB に肥大化することがあります。

**OOXML Font Cleaner** は、.NET Framework 4.8 で動作する軽量な Windows デスクトップアプリ（WinForms）です。ファイルをウィンドウにドラッグ＆ドロップするだけで、埋め込まれているフォントの一覧・サイズ・文書内での使用状況を可視化し、不要な埋め込みフォントを安全に削除できます。

## 主な機能

- **ドラッグ＆ドロップ対応**: 単一ファイル、複数ファイル、フォルダの一括ドロップに対応（`OOXML-Font-Cleaner.exe` アイコンへの直接ドロップ起動にも対応）
- **対応形式**:
  - Word (`.docx`, `.docm`, `.dotx`, `.dotm`)
  - Excel (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`) ※ Excel は OOXML 標準仕様上ネイティブのフォント埋め込み機能がないため通常は 0 件となりますが、非標準ツール等による `xl/fonts/` やフォントリレーションシップが存在する場合に検出・削除できます
  - PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm`, `.ppam`)
- **使用状況の自動判定と初期チェック**:
  - **使用中（外部フォント）**: 本文で使用されており、Windows 11 (25H2) / MS-Office 標準同梱ではないフォント（初期チェック OFF）
  - **使用中（Win/Office標準）**: 本文で使用されているが、Windows 11 (25H2) や MS-Office に標準同梱されているフォント（Noto Sans JP / Noto Serif JP・游ゴシック・メイリオ・MS ゴシック・BIZ UD・Segoe UI・Calibri・Aptos・Arial 等。閲覧環境側に存在するため **初期チェック ON**）
  - **定義のみ（本文未使用）**: テーマ・スライドマスター・レイアウト・未使用スタイル定義にのみ名前が残っているフォント（**初期チェック ON**）
  - **未使用**: 文書内のどこからも参照されていないフォント（**初期チェック ON**）
  - **孤立ファイル**: XML から参照されていない `ppt/fonts/`・`word/fonts/`・`xl/fonts/` 配下の孤立フォントデータ（**初期チェック ON**）
- **柔軟な選択操作**: 「すべて選択」「削除推奨を選択」「選択解除」＋チェックボックスによる個別選択
- **Per-Monitor V2 DPI 対応**: アプリケーションマニフェスト（`app.manifest`）への埋め込みにより、単一 `.exe` のままマルチモニタ・高 DPI 環境でのスケーリングおよびモニタ間移動時の動的リサイズに対応
- **安全な上書き保存とバックアップ**:
  - デフォルトで上書き前に `元ファイル名.bak.拡張子`（既存時は `.bak1`, `.bak2`...）を作成
  - デフォルトで元ファイルの更新日時を引き継ぐオプションを搭載（作成日時・アクセス日時は変更せず更新日時のみ維持）
  - 一時ファイルへ完全に書き出してからアトミックに置換するため、処理中断によるファイル破損を防止
- **操作性**: `Esc` キーでアプリケーションを即座に終了可能
- **OOXML 整合性の維持**:
  - フォントデータだけでなく `presentation.xml` / `fontTable.xml`、`.rels`、`[Content_Types].xml` の `<Override>` を整合性を保って更新
  - 全埋め込みフォント削除時は `embedTrueTypeFonts` フラグや Word の `settings.xml` の再埋め込み設定も解除
- **外部 DLL 依存なし**: .NET Framework 4.8 標準ライブラリのみで動作（追加ランタイム不要）

## 使い方

1. `OOXML-Font-Cleaner.exe` を起動します（ファイルやフォルダを直接 `.exe` アイコンへドラッグ＆ドロップして起動することも可能です）。
2. ウィンドウへ対象の Office 文書ファイルまたはフォルダをドラッグ＆ドロップ（または「ファイルを追加...」から選択）します。
3. 解析された埋め込みフォント一覧と削除推奨の初期チェック状態を確認し、必要に応じてチェックを調整します。
4. 「選択したフォントを削除して上書き保存」をクリックします（デフォルトで元ファイルと同じフォルダにバックアップが作成され、更新日時も引き継がれます）。

## 動作環境

- Windows 10 / Windows 11（.NET Framework 4.8）

## ビルド方法

### Visual Studio 2022

1. `OoxmlFontCleaner.sln` を開きます。
2. 構成を **Release** にして `OoxmlFontCleaner.WinForms` をビルドします。
3. 出力先: `src/OoxmlFontCleaner.WinForms/bin/Release/net48/`
   - `OOXML-Font-Cleaner.exe`（Core ロジック・マニフェスト統合済み単一実行ファイル）

### .NET CLI

```powershell
dotnet build OoxmlFontCleaner.sln -c Release
dotnet test OoxmlFontCleaner.sln -c Release --no-build
```

> ※ .NET 8 ランタイムが未インストールで .NET 9 / 10 等の新しいランタイムのみが入っている環境では、`$env:DOTNET_ROLL_FORWARD="Major"` を設定して `dotnet test` を実行してください。

## プロジェクト構成

```text
OOXML-Font-Cleaner/
├── OoxmlFontCleaner.sln
├── LICENSE
├── README.md
├── src/
│   ├── OoxmlFontCleaner.Core/       # OOXML 解析・フォント使用判定・安全削除ロジック (net48 / net8.0)
│   └── OoxmlFontCleaner.WinForms/   # WinForms UI アプリ (.NET Framework 4.8)
└── tests/
    └── OoxmlFontCleaner.Tests/      # xUnit 自動テスト (Word / Excel / PowerPoint 解析・削除・整合性検証)
```

## ライセンス

[MIT License](LICENSE)
