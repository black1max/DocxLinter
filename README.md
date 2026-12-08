# DocxLinter

MS Word 文書（`.docx`）に混在する直接書式の上書き、スペース連打による擬似インデント、見出し階層の崩れ、箇条書きインデントの不整合、図番（キャプション）の欠落・手打ちズレ・相互参照不整合を厳密に検出し、ルール定義（JSON / `.dotx` テンプレート）に沿って非破壊で自動整形する .NET 10 アプリケーションです。

## 主な特徴

1. **非破壊・安全設計**: 元ファイルは読み取り専用で開き、常に別名ファイル（`*_cleaned.docx` / `*_tracked.docx` / `*_commented.docx`）へ出力します。変更内容と図番マッピング（旧番号 → 新番号）は `*_audit.json` に保存されます。
2. **実効値ベースの厳密解析**: `styles.xml` の継承チェーン（`docDefaults` / `basedOn`）、`numbering.xml`、およびフィールドコード（`SEQ` / `STYLEREF` / `REF`）を解決して判定します。
3. **保護機構 & XMLスキーマ検証**: 数式（`<m:oMath>`）、目次（`TOC`）、改ページを含む段落や微小アイコン（50pt未満）を自動保護し、出力前に `OpenXmlValidator` によるスキーマ検証を実行します。
4. **4つの出力モード**:
   - クリーン整形出力（`.docx`）
   - 変更履歴付き出力（Track Changes: `<w:pPrChange>` / `<w:ins>` / `<w:del>`）
   - コメント指摘のみ出力（`comments.xml`）
   - 診断レポート出力（CSV / HTML / JSON）

## 取扱説明書

詳しい操作方法や全18ルールの解説は [docs/USER_MANUAL.md](docs/USER_MANUAL.md) を参照してください。ビルド後は実行ファイルと同じフォルダーの `docs\USER_MANUAL.md` に自動配置され、WPF アプリ内の **[ヘルプ (F1)]** ボタンまたは `F1` キーから直接閲覧できます。

## プロジェクト構成

- `src/DocxLinter.Core`: 解析・校正・出力エンジン（Open XML SDK v3）
- `src/DocxLinter.Cli`: コマンドラインツール（バッチ処理・CI向け）
- `src/DocxLinter.App`: 3ペイン構成 WPF デスクトップ UI（MVVM / ドラッグ＆ドロップ / オプション Word COM 連携）
- `tests/DocxLinter.Tests`: xUnit 自動テスト＆パフォーマンステスト
- `presets/`: ルール定義 JSON プリセット

## ビルド・テスト方法

初回のみローカル `NuGet.config` を指定してパッケージを復元してください:

```powershell
dotnet restore DocxLinter.slnx --configfile NuGet.config
dotnet build DocxLinter.slnx --no-restore -c Release
dotnet test DocxLinter.slnx --no-restore -c Release
```

## 単一 EXE の作成 (`mk_single_exe.bat`)

ランタイム不要の自己完結型単一実行ファイルを作成するには、リポジトリルートのバッチファイルを実行します:

```powershell
.\mk_single_exe.bat
```

実行後、`publish\` フォルダーに以下が生成されます（ネイティブ DLL もすべて単一 EXE 内に格納されます）:
* `publish\DocxLinter.App.exe`
* `publish\docs\USER_MANUAL.md`
* `publish\presets\*.json`

## VS Code でのデバッグ方法

`.vscode/` にデバッグ構成（`launch.json` / `tasks.json` / `settings.json`）を用意しています。

1. VS Code でリポジトリフォルダーを開きます（推奨拡張機能: `C# Dev Kit` / `C#`）。
2. 「実行とデバッグ」ビューから以下の構成を選択し、`F5` キーでデバッグ実行できます。
   * **DocxLinter (WPF GUI)**: デスクトップアプリをビルドして起動
   * **DocxLinter.Cli (対象ファイルを解析)**: 入力プロンプトで `.docx` パスを指定して CLI をデバッグ実行
   * **DocxLinter.Cli (取扱説明書表示)**: `manual` サブコマンドで CLI をデバッグ実行

## CLI 使用例

```powershell
# サンプル文書を生成
dotnet run --project src/DocxLinter.Cli --no-build -- generate-sample C:\Users\<ユーザー名>\Documents\sample.docx

# 診断とHTMLレポート出力
dotnet run --project src/DocxLinter.Cli --no-build -- analyze C:\Users\<ユーザー名>\Documents\sample.docx --report C:\Users\<ユーザー名>\Documents\report.html

# クリーン整形出力 / 変更履歴付き出力 / コメント指摘出力
dotnet run --project src/DocxLinter.Cli --no-build -- clean C:\Users\<ユーザー名>\Documents\sample.docx --mode clean
dotnet run --project src/DocxLinter.Cli --no-build -- clean C:\Users\<ユーザー名>\Documents\sample.docx --mode track
dotnet run --project src/DocxLinter.Cli --no-build -- clean C:\Users\<ユーザー名>\Documents\sample.docx --mode comment

# .dotx テンプレートからルールJSONを抽出
dotnet run --project src/DocxLinter.Cli --no-build -- import-template C:\Users\<ユーザー名>\Documents\standard.dotx --out my-rule.json
```
