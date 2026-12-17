#Requires -Version 5.1
<#
.SYNOPSIS
取得（または input の CSV の取り込み）から、部門別出力・公開前検査・配置・サマリー作成までを、1 コマンドで実行する。
.DESCRIPTION
既定は dry-run（サインイン、取得、ファイルの配置はしない。入力 CSV がある場合は、振り分けと公開前の検査だけ行う）。-Apply で本実行する。
Step 1: 取得（Graph）または、input フォルダーの最新 CSV の取り込み
Step 2: 部門別の公開用 CSV と、隔離 CSV の作成、公開前の検査
Step 3: 配置（Graph で SharePoint へ、または PC の同期フォルダーへ。prepareOnly なら配置しない）
Step 4: サマリーの作成（Markdown、サーバー不要の単一 HTML、集計の記録）
個人の情報（UPN、表示名）を含まない実行結果を、output/summary/latest-run.json に残す（dry-run でも、この記録だけは書く）。
プラン: A = Graph で取得 + Graph で配置、B = 手動 CSV + Graph で配置、C = Graph で取得 + 同期フォルダーへ配置、D = 手動 CSV + 同期フォルダーへ配置（Graph に接続しない）。
.EXAMPLE
.\scripts\Invoke-ReportPipeline.ps1
.EXAMPLE
.\scripts\Invoke-ReportPipeline.ps1 -Apply
.EXAMPLE
.\scripts\Invoke-ReportPipeline.ps1 -Apply -SourceMode localCsv -PublishMode localFolder
#>
[CmdletBinding()]
param(
    [switch]$Apply,
    [ValidateSet('auto', 'graph', 'localCsv')][string]$SourceMode,
    [ValidateSet('auto', 'graph', 'localFolder', 'prepareOnly')][string]$PublishMode,
    [string]$InputCsvPath,
    [switch]$RefreshMasterFromGraph,
    [switch]$UseExistingConsent,
    [switch]$DisconnectFirst,
    [string]$ConfigPath,
    [string]$MasterPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1')

$repoRoot = Split-Path -Parent $PSScriptRoot
$initialBase = if ($ConfigPath) { Split-Path -Parent ([IO.Path]::GetFullPath($ConfigPath)) } else { $repoRoot }
$summaryDirectory = Join-Path (Join-Path $initialBase 'output') 'summary'
$runPath = Join-Path $summaryDirectory 'latest-run.json'
$watch = [Diagnostics.Stopwatch]::StartNew()
$steps = [Collections.Generic.List[object]]::new()
$plan = 'PrepareOnly'
$run = [ordered]@{
    State = 'Running'; Apply = [bool]$Apply; Plan = $plan; SourceMode = ''; PublishMode = ''
    StartedAt = (Get-Date).ToString('s'); InputFile = ''; InputRows = 0; PublicRows = 0; QuarantineCount = 0; CountsMatch = $false
    Departments = @(); Uploads = @(); Top = @(); Surge = @(); SummaryMarkdown = ''; SummaryHtml = ''
    Steps = $steps; DurationSeconds = 0; FailedStep = ''; ErrorMessage = ''
}

function Write-Step {
    param([int]$Number, [string]$Status, [string]$Title, [double]$Seconds = 0)
    $steps.Add([pscustomobject][ordered]@{ Step = $Number; Title = $Title; Status = $Status; Seconds = [Math]::Round($Seconds, 2) })
    Write-Host ("##STEP {0}/4 {1} {2}" -f $Number, $Status, $Title)
}

function Save-Run {
    $run.DurationSeconds = [Math]::Round($watch.Elapsed.TotalSeconds, 2)
    if (-not (Test-Path -LiteralPath $summaryDirectory)) { [void](New-Item -ItemType Directory -Path $summaryDirectory) }
    [IO.File]::WriteAllText($runPath, ([pscustomobject]$run | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
}

$childCommon = @{}
if ($ConfigPath) { $childCommon.ConfigPath = $ConfigPath }
$currentStep = 0
try {
    $config = Get-ReportConfig -Path $ConfigPath
    $source = Resolve-SourceMode -Config $config -Override $SourceMode -InputCsvPath $InputCsvPath
    $resolvedPublish = Resolve-PublishMode -Config $config -Override $PublishMode
    $plan = switch ("$($source.Mode)/$resolvedPublish") {
        'graph/graph' { 'A' } 'localCsv/graph' { 'B' } 'graph/localFolder' { 'C' } 'localCsv/localFolder' { 'D' } default { 'PrepareOnly' }
    }
    $run.Plan = $plan
    $run.SourceMode = $source.Mode
    $run.PublishMode = $resolvedPublish
    $summaryDirectory = Join-Path $config.DataDirectory 'summary'
    $runPath = Join-Path $summaryDirectory 'latest-run.json'

    $useGraphMaster = [bool]($RefreshMasterFromGraph -or ($config.MasterSourceMode -eq 'graph' -and -not $MasterPath))
    $didDisconnect = $false

    # Step 1
    $currentStep = 1
    $stepWatch = [Diagnostics.Stopwatch]::StartNew()
    $inputPath = $source.InputPath
    if ($useGraphMaster -and $Apply) {
        Write-Host '##STEP 0/4 start Graph から所属一覧とライセンス数を一括取得'
        $masterArgs = @{ Apply = $true; Force = $true; DisconnectFirst = [bool]$DisconnectFirst; UseExistingConsent = [bool]($UseExistingConsent -or $config.UseExistingConsent) } + $childCommon
        if ($MasterPath) { $masterArgs.OutputPath = $MasterPath }
        $masterResult = & (Join-Path $PSScriptRoot 'Get-DepartmentMaster.ps1') @masterArgs
        $run['Licenses'] = @($masterResult.Skus)
        $didDisconnect = $true
        Write-Host '##STEP 0/4 done Graph から所属一覧とライセンス数を一括取得'
    } elseif ($useGraphMaster) {
        Write-Host '##STEP 0/4 skipped 所属一覧とライセンス数の一括取得（dry-run）'
    }
    if ($source.Mode -eq 'graph') {
        if ($Apply) {
            Write-Host '##STEP 1/4 start Graph からレポートを取得'
            $masterHint = Get-ConfiguredAccountHint -Purpose 'Master' -ConfigPath $ConfigPath
            $reportHint = Get-ConfiguredAccountHint -Purpose 'Report' -ConfigPath $ConfigPath
            $sameConfiguredAccount = [bool]($masterHint -and $reportHint -and ($masterHint -ieq $reportHint))
            $needReportDisconnect = if ($useGraphMaster) { -not $sameConfiguredAccount } else { [bool]($DisconnectFirst -and -not $didDisconnect) }
            $fetch = @{ Apply = $true; Force = $true; DisconnectFirst = $needReportDisconnect } + $childCommon
            [void](& (Join-Path $PSScriptRoot 'Get-CopilotReport.ps1') @fetch)
            Write-Step 1 'done' 'Graph からレポートを取得' $stepWatch.Elapsed.TotalSeconds
        } else {
            Write-Step 1 'skipped' 'Graph からレポートを取得（dry-run のため、サインインと取得はしません）' $stepWatch.Elapsed.TotalSeconds
        }
    } else {
        Write-Step 1 'done' 'input の CSV を取り込み（検査は、次の Step で行います）' $stepWatch.Elapsed.TotalSeconds
    }
    if ($source.Mode -eq 'localCsv') {
        $file = Get-Item -LiteralPath $inputPath
        $run.InputFile = $file.Name
    } elseif (Test-Path -LiteralPath $inputPath) { $run.InputFile = Split-Path -Leaf $inputPath }

    $effectiveMasterPath = if ($MasterPath) { $MasterPath } else { $config.MasterPath }
    $canValidate = (Test-Path -LiteralPath $inputPath -PathType Leaf) -and ($Apply -or -not $useGraphMaster -or (Test-Path -LiteralPath $effectiveMasterPath -PathType Leaf))
    if (-not $canValidate) {
        Write-Step 2 'skipped' '部門別出力と公開前の検査（取得済みのファイルがないため、dry-run では省略）'
        Write-Step 3 'skipped' '配置'
        Write-Step 4 'skipped' 'サマリーの作成'
        $run.State = 'DryRun'
    } else {
        # Step 2 と 3（同じスクリプトで、検査してから配置する）
        $currentStep = 2
        $stepWatch.Restart()
        Write-Host '##STEP 2/4 start 部門別出力と公開前の検査'
        $publish = @{ InputPath = $inputPath; SourceMode = $source.Mode; PublishMode = $resolvedPublish } + $childCommon
        if ($MasterPath) { $publish.MasterPath = $MasterPath }
        if ($Apply) { $publish.Apply = $true; $publish.DisconnectFirst = [bool]$DisconnectFirst }
        $result = & (Join-Path $PSScriptRoot 'Publish-DepartmentReports.ps1') @publish
        $publishSeconds = $stepWatch.Elapsed.TotalSeconds
        $run.InputRows = [int]$result.InputRows
        $run.PublicRows = [int]$result.PublicRows
        $run.QuarantineCount = [int]$result.QuarantineCount
        $run.CountsMatch = ($run.PublicRows + $run.QuarantineCount -eq $run.InputRows)
        $run.Departments = @($result.Departments | ForEach-Object { [pscustomobject]@{ Department = $_.Department; Rows = [int]$_.Rows } })
        Write-Step 2 'done' '部門別出力と公開前の検査' $publishSeconds
        $currentStep = 3
        if (-not $Apply) { Write-Step 3 'skipped' '配置（dry-run）' }
        elseif ($resolvedPublish -eq 'prepareOnly') { Write-Step 3 'skipped' '配置（prepareOnly）' }
        else {
            $run.Uploads = @($result.Uploads | ForEach-Object { [pscustomobject]@{ Department = $_.Department; Rows = [int]$_.Rows; Status = $_.Status; Replaced = [bool]$_.Replaced } })
            Write-Step 3 'done' "配置（$resolvedPublish）" 0
        }

        # Step 4
        $currentStep = 4
        if ($Apply) {
            $stepWatch.Restart()
            Write-Host '##STEP 4/4 start サマリーを作成'
            $summaryResult = & (Join-Path $PSScriptRoot 'New-DepartmentSummary.ps1') @childCommon
            $run.Top = @($summaryResult.Ranking)
            $run.Surge = @($summaryResult.SurgeDetail)
            $run.SummaryMarkdown = Split-Path -Leaf $summaryResult.Summary
            $run.SummaryHtml = Split-Path -Leaf $summaryResult.Html
            Copy-Item -LiteralPath $summaryResult.Html -Destination (Join-Path $summaryDirectory 'latest-summary.html') -Force
            Write-Step 4 'done' 'サマリーの作成' $stepWatch.Elapsed.TotalSeconds
            $run.State = 'Succeeded'
        } else {
            Write-Step 4 'skipped' 'サマリーの作成（dry-run）'
            $run.State = 'DryRun'
        }
        if (-not $run.CountsMatch) { throw '入力、公開用、隔離の件数が一致しません。' }
    }
    Save-Run
    Write-Host ("##RESULT {0} plan={1} input={2} public={3} quarantine={4} seconds={5}" -f $run.State, $plan, $run.InputRows, $run.PublicRows, $run.QuarantineCount, $run.DurationSeconds)
    [pscustomobject]$run
} catch {
    $run.State = 'Failed'
    $run.FailedStep = if ($currentStep -eq 0) { '事前準備' } else { "Step $currentStep" }
    # 実行結果の記録に、メールアドレスが混じらないようにする。
    $run.ErrorMessage = [regex]::Replace($_.Exception.Message, '[^\s"''<>]+@[^\s"''<>]+', '<redacted>')
    Save-Run
    Write-Host "##RESULT Failed step=$currentStep"
    throw
}
