# vba-project-template

Excel VBA プロジェクト（`.xlsm` / `.xlam` 等）を Claude Code で AI 修正するためのテンプレートリポジトリ。

## ワークフロー

1. このテンプレートから新しいリポジトリを作成（GitHub 上の **Use this template** ボタン）
2. 作成したリポジトリをローカルにクローン
3. 修正したい `.xlsm` / `.xlam` 等をリポジトリのルートに保存
4. Claude Code を起動し、修正したい内容を依頼
5. Claude Code が自動的に以下を実行:
   - `scripts/Export-ExcelMacros-Simple.ps1` で VBA ソースを `Macro<BaseName>/` に抽出
   - 抽出された `.bas` / `.cls` / `.frm` を編集
   - `scripts/Import-ExcelMacros-Simple.ps1` で `.xlsm` / `.xlam` に書き戻し
6. `git diff` で確認してコミット・プッシュ

Claude Code が遵守する詳細な運用ルールは [CLAUDE.md](./CLAUDE.md) を参照してください。

## 初回セットアップ

### 1. Excel のトラストセンター設定

スクリプトが VBA プロジェクトにアクセスできるよう、Excel の設定を1回だけ変更します。

1. Excel を起動
2. `[ファイル] → [オプション] → [トラストセンター] → [トラストセンターの設定]` を開く
3. 左メニューから `[マクロの設定]` を選択
4. **「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」** のチェックを **ON**
5. `[OK]` で閉じる

この設定は PC ごとに一度だけ必要で、再起動しても保持されます。

### 2. PowerShell 実行ポリシー

スクリプトは `-ExecutionPolicy Bypass` 付きで呼び出すため、システム全体のポリシー変更は不要です。社内ポリシーで実行制限がある環境ではシステム管理者に相談してください。

## 手動実行（Claude Code を使わない場合）

リポジトリのルート直下から実行します。

### エクスポート（.xlsm → ソース）

```powershell
powershell -ExecutionPolicy Bypass -File scripts/Export-ExcelMacros-Simple.ps1 -RootPath .
```

ルート配下の全 `.xlsm` / `.xlam` / `.xlsb` / `.xltm` / `.xls` 等を再帰的に処理し、各ファイルの隣に `Macro<BaseName>/` を作って VBA ソースを書き出します（UTF-8 BOM 付き）。

### インポート（ソース → .xlsm）

```powershell
powershell -ExecutionPolicy Bypass -File scripts/Import-ExcelMacros-Simple.ps1 -RootPath .
```

`Macro<BaseName>/` 配下の `.bas` / `.cls` / `.frm` を、対応する `.xlsm` / `.xlam` に書き戻します。実行のたびに `<元ファイル名>.bak_yyyyMMdd_HHmmss` が自動生成されます。

### 主なオプション

| パラメータ | 既定 | 用途 |
|---|---|---|
| `-RootPath <path>` | スクリプトのある場所 | 走査対象のフォルダ |
| `-WithBom $true\|$false` | `$true` | エクスポート時の UTF-8 BOM の有無 |
| `-Backup $true\|$false` | `$true` | インポート時の自動バックアップ |
| `-DryRun $true\|$false` | `$false` | インポート時、実書込みせずログだけ出力 |

## 既知の制約

- **パスワード保護されたファイル**（ブック暗号化または VBA プロジェクトパスワード）はスキップされます。事前に解除してから操作してください
- **対象ファイルを Excel で開いた状態**ではロック失敗します。閉じてから実行してください
- `.bak_*` および `_export_*.log` / `_import_*.log` は `.gitignore` 済みです

## ライセンス

（必要に応じて記載）
