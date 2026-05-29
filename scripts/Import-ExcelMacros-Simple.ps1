<#
.SYNOPSIS
    Macro<BaseName>フォルダ配下の .bas/.cls/.frm を、同階層のマクロ付きExcelへインポートする。

.DESCRIPTION
    Export-ExcelMacros-Simple.ps1 の逆方向。RootPath を再帰検索し、
    Macro<BaseName> フォルダと同階層の <BaseName>.xls* の組を見つけて、
    フォルダ内のコンポーネントをExcelへ書き戻す。

    エンコーディング: ソース(UTF-8 BOM有無自動判定) → 一時ファイル(CP932/BOMなし) → Excelへ Import。
    元のソースファイル(Macroフォルダ)は触らない。

    モジュール判別: 各ファイル先頭の Attribute VB_Name = "..." 行を見て決定。
    既存モジュール処理:
      - 標準/クラス/フォーム → Remove → Import
      - ドキュメントモジュール(ThisWorkbook/SheetN, Type=100) → CodeModule本文だけ差し替え
      - Excel側にしか無いモジュールは温存(削除しない)

.PARAMETER RootPath
    検索開始フォルダ。省略時はスクリプトの置かれているフォルダ。

.PARAMETER Backup
    書き戻し前に元ファイルを .bak_yyyyMMdd_HHmmss.<ext> として複製する。既定 $true。
    無人運用で誤書き換えからのロールバックを確実にするため、明示的に $false を渡さない限りバックアップを作成する。

.PARAMETER DryRun
    実書き込みせず、変更予定だけログに出力する。既定 $false。

.NOTES
    前提: Excelのトラストセンターで「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」が有効。
#>
[CmdletBinding()]
param(
    [string]$RootPath,
    [bool]  $Backup = $true,
    [bool]  $DryRun = $false
)

$ErrorActionPreference = 'Stop'

# -RootPath を省略した場合のみ「対話モード」とみなし、結果/エラーを MessageBox で通知する。
$wasInteractive = [string]::IsNullOrWhiteSpace($RootPath)

function Show-MessageBox {
    param(
        [string]$Body,
        [string]$Title = 'Import-ExcelMacros',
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
    Show-MessageBox -Body $msg -Title 'インポート エラー' -Icon 'Error'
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
    $dlg.Description         = "マクロをインポートするルートフォルダを選択してください (Macro<名前>/ と <名前>.xls* を再帰探索)"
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

$macroExts = @('.xlsm', '.xlsb', '.xltm', '.xls', '.xlam', '.xla')
$sjis      = [System.Text.Encoding]::GetEncoding(932)

$skippedItems = New-Object System.Collections.Generic.List[string]
$logPath      = Join-Path $RootPath ("_import_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".log")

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

function Get-VbNameFromFile {
    param([string]$Path)
    # ReadAllText with UTF8 encoding handles BOM transparently
    $text = [IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $m = [regex]::Match($text, '(?m)^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"')
    if ($m.Success) { return $m.Groups[1].Value }
    return $null
}

function Convert-Utf8ToCp932 {
    param([string]$SourcePath, [string]$DestPath)
    $text = [IO.File]::ReadAllText($SourcePath, [System.Text.Encoding]::UTF8)
    [IO.File]::WriteAllBytes($DestPath, $sjis.GetBytes($text))
}

function Test-Utf8File {
    # 返値: 問題なければ $null、問題があれば理由文字列。
    # UTF-16 (LE/BE) BOM を弾き、それ以外は strict UTF-8 でデコードして不正バイトを検出する。
    param([string]$Path)
    $bytes = [IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 2) {
        if ($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { return "UTF-16 LE と推定される (UTF-8 が必要)" }
        if ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) { return "UTF-16 BE と推定される (UTF-8 が必要)" }
    }
    $start = 0
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { $start = 3 }
    try {
        $strict = New-Object System.Text.UTF8Encoding($false, $true)
        [void]$strict.GetString($bytes, $start, $bytes.Length - $start)
        return $null
    } catch {
        return ("UTF-8 として解釈できないバイト列を含む: " + $_.Exception.Message)
    }
}

function Get-DocBodyForCodeModule {
    param([string]$Path)
    # Skip header: VERSION line, BEGIN..END block, Attribute lines.
    # Return body starting from first non-header line, joined with CRLF.
    $lines = [IO.File]::ReadAllLines($Path, [System.Text.Encoding]::UTF8)
    $inBegin   = $false
    $bodyStart = -1
    for ($i = 0; $i -lt $lines.Length; $i++) {
        $T = $lines[$i].Trim()
        if ($T -eq '') { continue }
        if ($i -eq 0 -and $T -like 'VERSION*') { continue }
        if ($T -eq 'BEGIN') { $inBegin = $true; continue }
        if ($T -eq 'END')   { $inBegin = $false; continue }
        if ($inBegin) { continue }
        if ($T -like 'Attribute *') { continue }
        $bodyStart = $i
        break
    }
    if ($bodyStart -lt 0) { return '' }
    return ($lines[$bodyStart..($lines.Length - 1)] -join "`r`n")
}

function Import-VbaComponents {
    param([object]$Workbook, [string]$MacroFolder)

    try {
        $project = $Workbook.VBProject
    } catch {
        throw "VBAプロジェクトへアクセスできません。Excelの『VBAプロジェクトオブジェクトモデルへのアクセスを信頼する』を有効化してください。 ($_)"
    }

    # 既存コンポーネントを Name → VBComponent でマップ化
    $existing = @{}
    foreach ($c in $project.VBComponents) { $existing[$c.Name] = $c }

    $componentFiles = Get-ChildItem -LiteralPath $MacroFolder -File |
        Where-Object { $_.Extension -in @('.bas', '.cls', '.frm') }

    if (-not $componentFiles -or $componentFiles.Count -eq 0) { return 0 }

    $count   = 0
    $tempDir = Join-Path $env:TEMP ("vbaimport_" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir | Out-Null

    try {
        foreach ($f in $componentFiles) {
            $encErr = Test-Utf8File -Path $f.FullName
            if ($encErr) {
                Add-Skip -Path $f.FullName -Reason ("エンコーディング不正: " + $encErr)
                continue
            }
            $vbName = Get-VbNameFromFile -Path $f.FullName
            if (-not $vbName) {
                Add-Skip -Path $f.FullName -Reason "VB_Name 不明 (Attribute VB_Name 行が見つからない)"
                continue
            }

            # CP932一時ファイル生成
            $tempPath = Join-Path $tempDir $f.Name
            try {
                Convert-Utf8ToCp932 -SourcePath $f.FullName -DestPath $tempPath
            } catch {
                Add-Skip -Path $f.FullName -Reason ("CP932変換失敗: " + $_.Exception.Message)
                continue
            }
            # .frm の場合は .frx も同居させる
            if ($f.Extension -ieq '.frm') {
                $frxSrc = [IO.Path]::ChangeExtension($f.FullName, '.frx')
                if (Test-Path -LiteralPath $frxSrc) {
                    $frxDest = [IO.Path]::ChangeExtension($tempPath, '.frx')
                    Copy-Item -LiteralPath $frxSrc -Destination $frxDest -Force
                }
            }

            $existingComp = $existing[$vbName]

            # ドキュメントモジュール (Type=100): Remove不可 → CodeModule差し替え
            if ($existingComp -and $existingComp.Type -eq 100) {
                if ($DryRun) {
                    Write-Log "[DryRun] ドキュメントモジュール本文置換: $vbName"
                    continue
                }
                try {
                    $cm = $existingComp.CodeModule
                    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
                    $body = Get-DocBodyForCodeModule -Path $f.FullName
                    if (-not [string]::IsNullOrEmpty($body)) { $cm.AddFromString($body) }
                    $count++
                } catch {
                    Add-Skip -Path $f.FullName -Reason ("ドキュメントモジュール置換失敗: " + $_.Exception.Message)
                }
                continue
            }

            # 標準/クラス/フォーム: 削除 → Import
            if ($DryRun) {
                $action = if ($existingComp) { '置換' } else { '新規追加' }
                Write-Log "[DryRun] $action`: $vbName"
                continue
            }
            try {
                if ($existingComp) {
                    $project.VBComponents.Remove($existingComp) | Out-Null
                }
                $project.VBComponents.Import($tempPath) | Out-Null
                $count++
            } catch {
                Add-Skip -Path $f.FullName -Reason ("Import失敗: " + $_.Exception.Message)
            }
        }
    } finally {
        try { Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue } catch {}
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
    throw "Excel COM を生成できません。Excelがインストールされていない可能性があります。 ($_)"
}
$excel.Visible            = $false
$excel.DisplayAlerts      = $false
$excel.AskToUpdateLinks   = $false
$excel.EnableEvents       = $false
$excel.AutomationSecurity = 3

# ---- Macroフォルダ ↔ Excelファイル のペア探索 ----
Write-Log "検索開始: $RootPath"
$macroFolders = Get-ChildItem -LiteralPath $RootPath -Recurse -Directory -Force -ErrorAction SilentlyContinue |
    Where-Object { $_.Name.Length -gt 5 -and $_.Name.Substring(0,5) -eq 'Macro' }

$pairs = @()
foreach ($mf in $macroFolders) {
    $baseName  = $mf.Name.Substring(5)
    $parentDir = $mf.Parent.FullName
    $matched   = $false
    foreach ($ext in $macroExts) {
        $candidate = Join-Path $parentDir ($baseName + $ext)
        if ((Test-Path -LiteralPath $candidate) -and -not ([IO.Path]::GetFileName($candidate)).StartsWith('~$')) {
            $pairs += [PSCustomObject]@{ ExcelPath = $candidate; MacroDir = $mf.FullName }
            $matched = $true
            break
        }
    }
    if (-not $matched) {
        $expected = ($macroExts | ForEach-Object { $baseName + $_ }) -join ', '
        Add-Skip -Path $mf.FullName -Reason ("対応する Excel ファイルが見つからない (期待: $expected)")
    }
}

if ($pairs.Count -eq 0) {
    Write-Log "対象ペアが見つかりません。" 'WARN'
} else {
    Write-Log "対象ペア: $($pairs.Count) 件"
}

$ok = 0; $ng = 0; $empty = 0

try {
    foreach ($p in $pairs) {
        Write-Log "処理中: $($p.ExcelPath)  ←  $($p.MacroDir)"

        if ($Backup -and -not $DryRun) {
            $bakPath = $p.ExcelPath + ".bak_" + (Get-Date -Format 'yyyyMMdd_HHmmss')
            try {
                Copy-Item -LiteralPath $p.ExcelPath -Destination $bakPath -Force
                Write-Log "バックアップ: $bakPath"
            } catch {
                Add-Skip -Path $p.ExcelPath -Reason ("バックアップ失敗: " + $_.Exception.Message)
                $ng++
                continue
            }
        }

        $wb = $null
        try {
            $wb = $excel.Workbooks.Open(
                $p.ExcelPath,
                0,           # UpdateLinks=No
                $false,      # ReadOnly=$false (書き込み)
                [Type]::Missing,
                "wrongPwd"   # ファイルパスワード保護されてたら即失敗
            )
            $cnt = Import-VbaComponents -Workbook $wb -MacroFolder $p.MacroDir

            if ($DryRun) {
                Write-Log "[DryRun] 変更件数: $cnt"
                try { $wb.Close($false) } catch {}
                if ($cnt -gt 0) { $ok++ } else { $empty++ }
            } elseif ($cnt -eq 0) {
                Write-Log "コンポーネント無し: $($p.ExcelPath)" 'WARN'
                try { $wb.Close($false) } catch {}
                $empty++
            } else {
                try {
                    $wb.Save()
                    try { $wb.Close($false) } catch {}
                    Write-Log "インポート: $cnt 件 → $($p.ExcelPath)"
                    $ok++
                } catch {
                    Add-Skip -Path $p.ExcelPath -Reason ("Save失敗: " + $_.Exception.Message)
                    try { $wb.Close($false) } catch {}
                    $ng++
                }
            }
        } catch {
            Add-Skip -Path $p.ExcelPath -Reason ("Excelで開けない/インポート失敗: " + $_.Exception.Message)
            $ng++
            if ($wb) { try { $wb.Close($false) } catch {} }
        } finally {
            if ($wb) {
                [Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
                $wb = $null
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
        "[インポート実行ログ]",
        ("出力日時 : " + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),
        ("RootPath : " + $RootPath),
        ("DryRun   : " + $DryRun),
        ("Backup   : " + $Backup),
        ("対象ペア : " + $pairs.Count),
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
    "対象ペア : $($pairs.Count)",
    "",
    "成功     : $ok",
    "失敗     : $ng",
    "空       : $empty",
    "スキップ : $($skippedItems.Count)",
    "",
    "ログ: $logPath"
) -join "`r`n"
$icon = if ($ng -gt 0 -or $skippedItems.Count -gt 0) { 'Warning' } else { 'Information' }
Show-MessageBox -Body $summary -Title 'インポート完了' -Icon $icon
