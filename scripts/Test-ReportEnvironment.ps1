#Requires -Version 5.1
<#
.SYNOPSIS
実行環境と権限を診断し、使えるプラン（A〜D）を示す。
.DESCRIPTION
-CheckGraph なし: この PC の状態だけを見る（PowerShell のバージョン、Microsoft.Graph.Authentication、input の CSV、config.json）。サインインも Graph の呼び出しもしない。
-CheckGraph あり:
  確認① Reports.Read.All（委任）でレポート取得 API を呼び、HTTP ステータスだけを見る（データは保存しない）。200 なら、Graph で取得できる。
  確認② Files.ReadWrite.All（委任）で、サインインとスコープの付与を確認する。付いていれば、Graph で SharePoint へ配置できる。
プラン: A = 確認①②とも OK（Graph で取得し、Graph で配置）、B = ②だけ OK（手動 CSV を input に入れ、Graph で配置）、
C = ①だけ OK（Graph で取得し、同期フォルダーへ配置）、D = どちらも NG（手動 CSV を input に入れ、同期フォルダーへ配置。Graph は使わない）。
診断の結果は、個人情報を含まない記録（output/summary/latest-environment-check.json）に残す。
.EXAMPLE
.\scripts\Test-ReportEnvironment.ps1
.EXAMPLE
.\scripts\Test-ReportEnvironment.ps1 -CheckGraph
.EXAMPLE
.\scripts\Test-ReportEnvironment.ps1 -CheckGraph -DisconnectFirst -SwitchAccount
#>
[CmdletBinding()]
param(
    [switch]$CheckGraph,
    [switch]$DisconnectFirst,
    [switch]$SwitchAccount,
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1')

$checks = [Collections.Generic.List[object]]::new()
function Add-Check {
    param([string]$Name, [ValidateSet('OK', 'NG', 'Info', 'Skipped')][string]$Status, [string]$Detail)
    $checks.Add([pscustomobject][ordered]@{ Name = $Name; Status = $Status; Detail = $Detail })
}

# 1. PowerShell
$psVersion = $PSVersionTable.PSVersion
$editionName = [string]$PSVersionTable.PSEdition
if ($psVersion.Major -gt 7 -or ($psVersion.Major -eq 7 -and $psVersion.Minor -ge 2)) {
    Add-Check 'PowerShell のバージョン' 'OK' "$psVersion（PowerShell 7 推奨環境）"
} elseif ($psVersion.Major -gt 5 -or ($psVersion.Major -eq 5 -and $psVersion.Minor -ge 1)) {
    Add-Check 'PowerShell のバージョン' 'OK' "$psVersion（Windows PowerShell 5.1 互換モードで実行可能。PowerShell 7.2 以上を推奨）"
} else {
    Add-Check 'PowerShell のバージョン' 'NG' "$psVersion（5.1 以上が必要です）"
}

# 2. Microsoft.Graph.Authentication
$graphModule = Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Sort-Object Version -Descending | Select-Object -First 1
if ($null -ne $graphModule) { Add-Check 'Microsoft.Graph.Authentication' 'OK' "導入済み（$($graphModule.Version)）" }
else { Add-Check 'Microsoft.Graph.Authentication' 'Info' '未導入です。Graph を使うプラン（A・B・C）では、Install-Module Microsoft.Graph.Authentication -Scope CurrentUser が必要です。プラン D（Graph を使わない）では不要です。' }

# 3. 設定
$config = $null
$sampleConfigPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'config.sample.json'
try {
    $config = Get-ReportConfig -Path $ConfigPath
    Add-Check 'config.json' 'OK' "読み込めました（sourceMode=$($config.SourceMode)、publishMode=$($config.PublishMode)）"
} catch {
    Add-Check 'config.json' 'Info' 'まだ作成されていません（初期設定時に config.sample.json から作成します）。'
}
$effectiveConfig = if ($null -ne $config) { $config } elseif ([string]::IsNullOrWhiteSpace($ConfigPath) -and (Test-Path -LiteralPath $sampleConfigPath -PathType Leaf)) { Get-ReportConfig -Path $sampleConfigPath } else { $null }

$latest = $null
$sourceMode = $null
$publishMode = $null
if ($null -ne $effectiveConfig) {
    $latest = Get-LatestInputCsv -Directory $effectiveConfig.InputDirectory
    if ($null -ne $latest) { Add-Check 'input の CSV' 'OK' "最新: $($latest.Name)（$($latest.LastWriteTime.ToString('yyyy-MM-dd HH:mm'))、$([Math]::Round($latest.Length / 1KB)) KB）" }
    else { Add-Check 'input の CSV' 'Info' "CSV がありません（$($effectiveConfig.InputDirectory)）。管理センターからダウンロードした CSV を入れると、手動 CSV のプラン（B・D）が使えます。" }
    try { $sourceMode = (Resolve-SourceMode -Config $effectiveConfig).Mode } catch { $sourceMode = $null }
    $publishMode = Resolve-PublishMode -Config $effectiveConfig
    Add-Check '取得元（sourceMode の判定）' 'Info' $(if ($sourceMode) { $sourceMode } else { '決められません（localCsv を指定していますが、CSV がありません）' })
    Add-Check '配置先（publishMode の判定）' 'Info' $publishMode
    if ($effectiveConfig.LocalPublishDirectory) {
        if (Test-Path -LiteralPath $effectiveConfig.LocalPublishDirectory -PathType Container) { Add-Check 'localPublishDirectory' 'OK' '同期フォルダー（配置先）が見つかりました。' }
        else { Add-Check 'localPublishDirectory' 'NG' '設定されたフォルダーが見つかりません。' }
    } else { Add-Check 'localPublishDirectory' 'Info' '未設定です（同期フォルダーへ配置するプラン C・D では、設定が必要です）。' }
    if (Test-Path -LiteralPath $effectiveConfig.MasterPath -PathType Leaf) { Add-Check '所属の一覧' 'OK' '見つかりました。' }
    elseif ($effectiveConfig.MasterSourceMode -eq 'graph') { Add-Check '所属の一覧' 'OK' 'masterSourceMode=graph（本実行時に Graph から一括取得します）' }
    else { Add-Check '所属の一覧' 'Info' "まだ配置されていません（$($effectiveConfig.MasterPath)）。" }
}

$hintMaster = [bool](Get-ConfiguredAccountHint -Purpose 'Master' -ConfigPath $ConfigPath)
$hintReport = [bool](Get-ConfiguredAccountHint -Purpose 'Report' -ConfigPath $ConfigPath)
$hintPublish = [bool](Get-ConfiguredAccountHint -Purpose 'Publish' -ConfigPath $ConfigPath)
$hintSummary = "所属取得=" + $(if ($hintMaster) { '設定あり' } else { '未設定' }) +
               "、レポート取得=" + $(if ($hintReport) { '設定あり' } else { '未設定' }) +
               "、SPO配置=" + $(if ($hintPublish) { '設定あり' } else { '未設定' })
Add-Check 'アカウント自動選択（.env / 環境変数）' 'Info' ($hintSummary + '（設定すると LoginHint と自動切り替えが有効になります）')

# 4. Graph の確認（-CheckGraph のときだけ）
$check1 = 'Skipped'
$check2 = 'Skipped'
if ($CheckGraph) {
    if ($null -eq $graphModule) { throw 'Microsoft.Graph.Authentication が未導入のため、-CheckGraph は実行できません。' }
    if ($null -eq $effectiveConfig) { throw '設定ファイルを読み込めないため、-CheckGraph は実行できません。' }
    try {
        $reportHint = Get-ConfiguredAccountHint -Purpose 'Report' -ConfigPath $ConfigPath
        [void](Connect-ReportGraph -Config $effectiveConfig -Scopes @('Reports.Read.All') -DisconnectFirst:$DisconnectFirst -AccountHint $reportHint)
        $response = Invoke-ReportGraphRequest -Uri "/copilot/reports/getMicrosoft365CopilotUsageUserDetail(period='D28')"
        if ($response.Status -eq 200) { $check1 = 'OK'; Add-Check '確認① レポートの取得（Reports.Read.All）' 'OK' 'HTTP 200。Graph で取得できます。' }
        else {
            $check1 = 'NG'
            Add-Check '確認① レポートの取得（Reports.Read.All）' 'NG' "HTTP $($response.Status)。実行者のロール（レポート閲覧者、AI 管理者、Teams 管理者、Exchange 管理者、SharePoint 管理者など）と、アプリへの管理者の同意を確認してください。手動 CSV（プラン B・D）なら、取得は不要です。"
        }
    } catch {
        $check1 = 'NG'
        Add-Check '確認① レポートの取得（Reports.Read.All）' 'NG' ([regex]::Replace($_.Exception.Message, '[^\s"''<>]+@[^\s"''<>]+', '<redacted>'))
    }
    try {
        $publishHint = Get-ConfiguredAccountHint -Purpose 'Publish' -ConfigPath $ConfigPath
        [void](Connect-ReportGraph -Config $effectiveConfig -Scopes @('Files.ReadWrite.All') -DisconnectFirst:$SwitchAccount -AccountHint $publishHint)
        $check2 = 'OK'
        Add-Check '確認② ファイルの配置（Files.ReadWrite.All）' 'OK' 'サインインでき、スコープが付いています。Graph で SharePoint へ配置できます（配置先のサイトへの書き込み権限は、実行時に確認します）。'
    } catch {
        $check2 = 'NG'
        Add-Check '確認② ファイルの配置（Files.ReadWrite.All）' 'NG' ([regex]::Replace($_.Exception.Message, '[^\s"''<>]+@[^\s"''<>]+', '<redacted>') + ' 同期フォルダーへの配置（プラン C・D）なら、Graph の権限は不要です。')
    }
} else {
    Add-Check '確認①②（Graph）' 'Skipped' '-CheckGraph を付けると、Reports.Read.All（確認①）と Files.ReadWrite.All（確認②）を確認します。'
}

# 5. 推奨プラン
$recommended = 'Unknown'
$note = ''
if ($CheckGraph) {
    $recommended = switch ("$check1/$check2") { 'OK/OK' { 'A' } 'NG/OK' { 'B' } 'OK/NG' { 'C' } default { 'D' } }
    $note = switch ($recommended) {
        'A' { 'Graph で取得し、Graph で SharePoint へ配置します。' }
        'B' { '管理センターの CSV を input に入れ、Graph で SharePoint へ配置します。' }
        'C' { 'Graph で取得し、PC の同期フォルダー（localPublishDirectory）へ配置します。' }
        'D' { '管理センターの CSV を input に入れ、PC の同期フォルダー（localPublishDirectory）へ配置します。Graph は使いません。' }
    }
} else {
    $recommended = 'Unknown'
    $note = '現在の設定では、取得元が ' + $(if ($sourceMode) { $sourceMode } else { '未決定' }) + '、配置先が ' + $(if ($publishMode) { $publishMode } else { '未決定' }) + ' です。Graph の権限は、-CheckGraph で確認してください。'
}
Add-Check '推奨プラン' 'Info' $(if ($recommended -eq 'Unknown') { "未確認。$note" } else { "プラン $recommended。$note" })

$result = [pscustomobject][ordered]@{
    CheckedAt = (Get-Date).ToString('s'); PSVersion = $psVersion.ToString(); PSEdition = $editionName
    GraphChecked = [bool]$CheckGraph; Check1 = $check1; Check2 = $check2
    SourceMode = $sourceMode; PublishMode = $publishMode; RecommendedPlan = $recommended; Checks = $checks.ToArray()
}
foreach ($check in $checks) { Write-Host ("[{0,-7}] {1}: {2}" -f $check.Status, $check.Name, $check.Detail) }
if ($null -ne $effectiveConfig) {
    $summaryDirectory = Join-Path $effectiveConfig.DataDirectory 'summary'
    if (-not (Test-Path -LiteralPath $summaryDirectory)) { [void](New-Item -ItemType Directory -Path $summaryDirectory) }
    [IO.File]::WriteAllText((Join-Path $summaryDirectory 'latest-environment-check.json'), ($result | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
}
$result
