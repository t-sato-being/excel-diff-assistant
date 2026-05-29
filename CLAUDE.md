# Repository Guide for Claude Code

このリポジトリは Excel VBA プロジェクト（`.xlsm` / `.xlam` 等）を Claude Code で AI 修正するためのテンプレートです。ユーザーから VBA コードの修正依頼を受けたら、必ずこのガイドに従って動作してください。

## レイアウト

```
<repo root>/
├─ scripts/                              PowerShell ツーリング
│  ├─ Export-ExcelMacros-Simple.ps1
│  └─ Import-ExcelMacros-Simple.ps1
├─ <Name>.xlsm | .xlam | .xlsb | .xltm   ユーザーが配置するワークブック（複数可）
└─ Macro<Name>/                          抽出された VBA ソース（UTF-8 BOM 付き）
   └─ *.bas / *.cls / *.frm / *.frx
```

ワークブックは複数あって構いません。各 `.xlsm` / `.xlam` の隣に `Macro<BaseName>/` フォルダが作られます。

## VBA 修正依頼を受けたときの手順

### Step 1: エクスポートの要否を判定

次のいずれかに該当する場合、修正に入る前に**必ずエクスポートを実行**します:

- 対象ワークブックに対応する `Macro<BaseName>/` フォルダが存在しない
- ワークブックの最終更新日時が `Macro<BaseName>/` 配下のいずれかのファイルより新しい
- ユーザーが「再エクスポートして」「最新で見て」と明示的に指示した

エクスポートコマンド（リポジトリのルートから実行）:

```powershell
powershell -ExecutionPolicy Bypass -File scripts/Export-ExcelMacros-Simple.ps1 -RootPath .
```

スクリプトは裏で Excel を起動するため、ユーザーが対象ワークブックを Excel で開いているとロック失敗します。その場合は Excel を閉じてもらってから再実行してください。

### Step 2: ソースを編集

`Macro<BaseName>/` 配下のテキストファイルを Read/Edit で直接編集します:

- エンコーディングは UTF-8 (BOM 付き)。Read/Edit はそのまま使えます
- **`.frx` は絶対に編集しないでください** — フォームのレイアウト情報を持つバイナリです
- `.frm` を編集する場合、**ヘッダ部分**（`VERSION ...` 行、`BEGIN ... END` ブロック、`Attribute VB_Name = "..."` などの `Attribute` 行）は変更しないこと。VBA コード本体だけを修正してください
- `.cls` の `VERSION` 行や `Attribute` 行も同様に触らないこと

### Step 3: インポートでワークブックに反映

> **重要（インポートのタイミング）**
> インポートは `.xlsm` / `.xlam` 本体を実際に書き換える操作です。**原則として、ソース編集が終わった時点でいったん停止し、変更したテキストの差分をユーザーに提示してください。** インポートは実行せず、ユーザーから「インポートして」と明示の指示を受けてから Step 3 を実行します。修正の良し悪しはテキスト側の差分レビューで判断する、というこのテンプレートの方針に沿うためです。
>
> 例外：ユーザーが「実装からインポートまで一気にやって」と明示した場合、またはタイポ修正など軽微で確実な変更の場合は、確認を省いて続けて構いません。
>
> インポート実行前には、対象ワークブックが Excel で開かれていないか確認を促してください（開いているとロック失敗します）。

ユーザーの指示を受けたら:

```powershell
powershell -ExecutionPolicy Bypass -File scripts/Import-ExcelMacros-Simple.ps1 -RootPath .
```

実行のたびに `<元ファイル名>.bak_yyyyMMdd_HHmmss` が自動生成されます（ロールバック用）。`-Backup $true` が既定なので、`-Backup $false` は**渡さないでください**。

## ログの読み方

両スクリプトとも処理単位でスキップする設計です。実行後、ルートに `_export_yyyyMMdd_HHmmss.log` または `_import_yyyyMMdd_HHmmss.log` が出るので、サマリと「スキップ詳細」を確認し、必要があればユーザーに伝えてください。

| スキップ理由（ログ） | 対応 |
|---|---|
| `パスワードが正しくありません` / `VBProject にアクセスできません` | ブック暗号化または VBA プロジェクト保護がかかっている。ユーザーに解除を依頼 |
| `ロック中` / `Excelで開けない` | ユーザーが対象ファイルを Excel で開いている。閉じてもらう |
| `エンコーディング不正` (Import) | ソースファイルが UTF-8 でなくなっている。エンコーディングを確認 |
| `VB_Name 不明` (Import) | `.bas` / `.cls` / `.frm` のヘッダが壊れている。Step 2 の禁則事項を再確認 |

## Git のコミット方針

- `.xlsm` / `.xlam` 本体と、対応する `Macro<BaseName>/` 配下のソース**両方をコミット**します（差分レビューはテキスト側で行う）
- `.bak_*` / `_export_*.log` / `_import_*.log` は `.gitignore` 済み

## 環境要件

ユーザー側で次のセットアップが必要です（[README.md](./README.md) 参照）:

- Excel がインストールされていること
- Excel のトラストセンターで「**VBA プロジェクト オブジェクト モデルへのアクセスを信頼する**」が有効

未設定の状態でスクリプトを叩くと `VBProject にアクセスできません` というエラーがログに出るので、その場合はユーザーに README の手順を案内してください。
