<#
.SYNOPSIS
    指定フォルダ配下のマクロ付きExcelからVBAコンポーネントをエクスポートする（単純版）。

.DESCRIPTION
    .xlsm / .xlsb / .xltm / .xls / .xlam / .xla を再帰検索し、
    各ファイルと同階層に "Macro<ファイル名(拡張子なし)>" フォルダを作成して
    VBAコンポーネント (.bas/.cls/.frm/.frx) を上書きで書き出す。
    Git管理を前提とするため、差分検出や旧版の退避は行わない（無条件上書き）。
    ファイルロック等で上書きできなかった場合はスキップし、
    実行終了時に RootPath 直下のログファイルに一覧をまとめて出力する。

.PARAMETER RootPath
    検索開始フォルダ。省略時はスクリプトの置かれているフォルダ。

.PARAMETER WithBom
    UTF-8 BOM付きで保存する場合 $true (既定)。BOM無しが望ましい場合は -WithBom:$false。

.NOTES
    前提: Microsoft Excel がインストールされ、
          [ファイル]→[オプション]→[トラストセンター]→[トラストセンターの設定]
          →[マクロの設定] で「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」
          が有効になっていること。
#>
[CmdletBinding()]
param(
    [string]$RootPath,
    [bool]  $WithBom = $true
)

$ErrorActionPreference = 'Stop'

# -RootPath を省略した場合のみ「対話モード」とみなし、結果/エラーを MessageBox で通知する。
$wasInteractive = [string]::IsNullOrWhiteSpace($RootPath)

function Show-MessageBox {
    param(
        [string]$Body,
        [string]$Title = 'Export-ExcelMacros',
        [ValidateSet('Information','Warning','Error')] [string]$Icon = 'Information'
    )
    if (-not $wasInteractive) { return }
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        [System.Windows.Forms.MessageBox]::Show($Body, $Title, 'OK', $Icon) | Out-Null
    } catch {}
}

# 未捕捉の終端エラーを MessageBox で表示してから終了
trap {
    $msg = $_.Exception.Message
    if ($_.InvocationInfo -and $_.InvocationInfo.PositionMessage) {
        $msg += "`r`n`r`n" + $_.InvocationInfo.PositionMessage
    }
    Show-MessageBox -Body $msg -Title 'エクスポート エラー' -Icon 'Error'
    break
}

# RootPath 解決: -RootPath 未指定なら GUI でフォルダ選択
if ([string]::IsNullOrWhiteSpace($RootPath)) {
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    } catch {
        throw "フォルダ選択ダイアログを表示できません (System.Windows.Forms 読み込み失敗)。-RootPath で明示指定してください。 ($_)"
    }
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description         = "VBAコンポーネントをエクスポートするルートフォルダを選択してください (.xls* を再帰探索)"
    $dlg.ShowNewFolderButton = $false
    if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
        $dlg.SelectedPath = $PSScriptRoot
    }
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Write-Host ("[{0}] [WARN] ルートフォルダの選択がキャンセルされました。終了します。" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
        return
    }
    $RootPath = $dlg.SelectedPath
}
$RootPath = (Resolve-Path -LiteralPath $RootPath).ProviderPath

# 対象拡張子
$macroExts = @('.xlsm', '.xlsb', '.xltm', '.xls', '.xlam', '.xla')

# VBAエクスポート時の既定エンコーディング（日本語環境では CP932/Shift-JIS）
$sjis = [System.Text.Encoding]::GetEncoding(932)
$utf8 = New-Object System.Text.UTF8Encoding($WithBom)

# スキップ報告用バッファ
$skippedItems = New-Object System.Collections.Generic.List[string]
$logPath      = Join-Path $RootPath ("_export_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".log")

function Write-Log {
    param([string]$Message, [ValidateSet('INFO','WARN','ERROR')] [string]$Level = 'INFO')
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    Write-Host "[$ts] [$Level] $Message"
}

function Add-Skip {
    param([string]$Path, [string]$Reason)
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $skippedItems.Add("[$ts] $Path :: $Reason") | Out-Null
    Write-Log "SKIP: $Path ($Reason)" 'WARN'
}

function Convert-FileToUtf8 {
    param([string]$Path)
    # .frx はバイナリなので変換しない
    if ([IO.Path]::GetExtension($Path) -ieq '.frx') { return }
    try {
        $text = [IO.File]::ReadAllText($Path, $sjis)
        [IO.File]::WriteAllText($Path, $text, $utf8)
    } catch {
        Add-Skip -Path $Path -Reason ("UTF-8変換に失敗: " + $_.Exception.Message)
    }
}

function Export-VbaComponents {
    param([object]$Workbook, [string]$ExportFolder)

    try {
        $project = $Workbook.VBProject
    } catch {
        throw "VBAプロジェクトへアクセスできません。Excelの『VBAプロジェクトオブジェクトモデルへのアクセスを信頼する』を有効化してください。 ($_)"
    }

    $count = 0
    foreach ($comp in $project.VBComponents) {
        # 1=StdModule, 2=ClassModule, 3=MSForm, 100=Document
        switch ($comp.Type) {
            1       { $ext = 'bas' }
            2       { $ext = 'cls' }
            3       { $ext = 'frm' }   # .frx も同時生成される
            100     { $ext = 'cls' }
            default { continue }
        }
        # 中身が空のドキュメントモジュール (ThisWorkbook/Sheet1 等) は不要
        if ($comp.Type -eq 100 -and $comp.CodeModule.CountOfLines -eq 0) { continue }

        $outPath = Join-Path $ExportFolder ("{0}.{1}" -f $comp.Name, $ext)

        # Excel の VBComponent.Export は同名ファイルを無条件で上書きするが、
        # 出力先が他プロセスにロックされている場合はここで例外になる → スキップ
        try {
            $comp.Export($outPath)
        } catch {
            Add-Skip -Path $outPath -Reason ("Export失敗(ロック中?): " + $_.Exception.Message)
            continue
        }
        Convert-FileToUtf8 -Path $outPath
        $count++
    }
    return $count
}

# ---- 事前チェック ----
if (-not (Test-Path -LiteralPath $RootPath)) {
    throw "RootPath が見つかりません: $RootPath"
}
try {
    $excel = New-Object -ComObject Excel.Application
} catch {
    throw "Excel COM を生成できません。Excel がインストールされていない可能性があります。 ($_)"
}
$excel.Visible            = $false
$excel.DisplayAlerts      = $false
$excel.AskToUpdateLinks   = $false
$excel.EnableEvents       = $false
$excel.AutomationSecurity = 3   # msoAutomationSecurityForceDisable

# ---- 対象ファイル収集 ----
Write-Log "検索開始: $RootPath"
$files = @(Get-ChildItem -LiteralPath $RootPath -Recurse -File -Force -ErrorAction SilentlyContinue |
         Where-Object { $macroExts -contains $_.Extension.ToLower() } |
         Where-Object { -not $_.Name.StartsWith('~$') })   # Excelロックファイル除外

if ($files.Count -eq 0) {
    Write-Log "対象ファイルが見つかりません。" 'WARN'
} else {
    Write-Log "対象ファイル: $($files.Count) 件"
}

$ok = 0; $ng = 0; $empty = 0

try {
    foreach ($f in $files) {
        Write-Log "処理中: $($f.FullName)"

        $exportFolder = Join-Path $f.DirectoryName ("Macro" + $f.BaseName)
        try {
            if (-not (Test-Path -LiteralPath $exportFolder)) {
                New-Item -ItemType Directory -Path $exportFolder -Force | Out-Null
            }
        } catch {
            Add-Skip -Path $exportFolder -Reason ("出力フォルダ作成失敗: " + $_.Exception.Message)
            $ng++
            continue
        }

        $wb = $null
        try {
            $wb = $excel.Workbooks.Open(
                $f.FullName,
                0,           # UpdateLinks=No
                $true,       # ReadOnly
                [Type]::Missing,
                "wrongPwd"   # 仮パスワード:保護ファイルは即失敗させてスキップ
            )
            $cnt = Export-VbaComponents -Workbook $wb -ExportFolder $exportFolder
            if ($cnt -eq 0) {
                Write-Log "VBAコンポーネント無し: $($f.Name)" 'WARN'
                $empty++
            } else {
                Write-Log "出力: $cnt 件 → $exportFolder"
                $ok++
            }
        } catch {
            Add-Skip -Path $f.FullName -Reason ("Excelで開けない/エクスポート失敗: " + $_.Exception.Message)
            $ng++
        } finally {
            if ($wb) {
                try { $wb.Close($false) } catch {}
                [Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
            }
        }
    }
} finally {
    try { $excel.Quit() } catch {}
    [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# ---- 実行ログ出力 (常時) ----
try {
    $lines = @(
        "[エクスポート実行ログ]",
        ("出力日時      : " + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),
        ("RootPath      : " + $RootPath),
        ("WithBom       : " + $WithBom),
        ("対象ファイル数: " + $files.Count),
        "",
        "[サマリ]",
        ("成功     : " + $ok),
        ("失敗     : " + $ng),
        ("空       : " + $empty),
        ("スキップ : " + $skippedItems.Count),
        ""
    )
    if ($skippedItems.Count -gt 0) {
        $lines += "[スキップ詳細]"
        $lines += $skippedItems
        $lines += ""
    }
    [IO.File]::WriteAllText($logPath, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    if ($skippedItems.Count -gt 0) {
        Write-Log "実行ログ: $logPath (スキップ $($skippedItems.Count) 件)" 'WARN'
    } else {
        Write-Log "実行ログ: $logPath"
    }
} catch {
    Write-Log "実行ログ書き込みに失敗: $_" 'ERROR'
}

Write-Log ("完了。 成功:{0} 失敗:{1} 空:{2} スキップ:{3}" -f $ok, $ng, $empty, $skippedItems.Count)

# 対話モード時のみ、結果サマリを MessageBox で通知
$summary = @(
    "対象ファイル : $($files.Count)",
    "",
    "成功     : $ok",
    "失敗     : $ng",
    "空       : $empty",
    "スキップ : $($skippedItems.Count)",
    "",
    "ログ: $logPath"
) -join "`r`n"
$icon = if ($ng -gt 0 -or $skippedItems.Count -gt 0) { 'Warning' } else { 'Information' }
Show-MessageBox -Body $summary -Title 'エクスポート完了' -Icon $icon
