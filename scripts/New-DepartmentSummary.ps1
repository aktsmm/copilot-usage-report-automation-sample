#Requires -Version 7.2
<#
.SYNOPSIS
部門別の公開用 CSV から、利用部門の上位 3 と、前回から急に伸びた部門を示す、簡易なサマリーを作る。
.DESCRIPTION
サインインも Graph の呼び出しもしない。部門別の公開用 CSV（個人の情報を含まない）だけを読む。
集計は毎回同じ結果になる処理で、AI の推論は使わない。所見の文章は、出力した集計表を GitHub Copilot に渡して作る（README の例）。
実行すると、集計の記録（JSON）を残す。次回の実行で、最新の記録と比べて、伸びた部門を出す。
利用者が MinUsers 人に満たない部門は、個人が推測されうるため、順位から除く。
.EXAMPLE
.\scripts\New-DepartmentSummary.ps1
#>
[CmdletBinding()]
param(
    [string]$ReportsDirectory,
    [string]$OutputDirectory,
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1') -Force

$config = Get-ReportConfig -Path $ConfigPath
if ([string]::IsNullOrWhiteSpace($ReportsDirectory)) { $ReportsDirectory = Join-Path $config.DataDirectory 'department-reports' }
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) { $OutputDirectory = Join-Path $config.DataDirectory 'summary' }
if (-not (Test-Path -LiteralPath $ReportsDirectory -PathType Container)) {
    throw "部門別の公開用 CSV のフォルダーがありません: $ReportsDirectory。先に Publish-DepartmentReports.ps1 -Apply -PrepareOnly を実行してください。"
}

$columns = Get-ExportColumns
$publicHeaders = @(@($columns.name) | Where-Object { $_ -cnotin @('Display Name', 'User Principal Name') }) + @('Department', 'Anonymous ID')
$byDepartment = @{}
$refreshDate = $null
foreach ($file in Get-ChildItem -LiteralPath $ReportsDirectory -Filter 'copilot-usage-user-detail-d28.csv' -Recurse -File) {
    $rows = @(Read-ReportCsv $file.FullName $publicHeaders)
    foreach ($row in $rows) {
        if (-not $byDepartment.ContainsKey($row.Department)) { $byDepartment[$row.Department] = [Collections.Generic.List[object]]::new() }
        $byDepartment[$row.Department].Add($row)
        if ($null -eq $refreshDate -and $row.'Report Refresh Date') { $refreshDate = $row.'Report Refresh Date' }
    }
}
if ($byDepartment.Count -eq 0) { throw '部門別の公開用 CSV に、行がありません。' }
$refresh = [datetime]::MinValue
if (-not [datetime]::TryParse([string]$refreshDate, [ref]$refresh)) { throw 'Report Refresh Date を読み取れません。' }
$stats = @(Get-DepartmentStats -RowsByDepartment $byDepartment)

if (-not (Test-Path -LiteralPath $OutputDirectory)) { [void](New-Item -ItemType Directory -Path $OutputDirectory) }
$previous = $null
foreach ($snapshot in Get-ChildItem -LiteralPath $OutputDirectory -Filter 'department-stats-*.json' -File | Sort-Object Name -Descending) {
    $candidate = Get-Content -LiteralPath $snapshot.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
    if ([datetime]$candidate.RefreshDate -lt $refresh) { $previous = $candidate; break }
}

$ranking = @(Get-DepartmentRanking -Stats $stats -MinUsers $config.MinUsers)
$small = @($stats | Where-Object { $_.Users -lt $config.MinUsers })
$surge = @()
if ($null -ne $previous) { $surge = @(Get-DepartmentSurge -Current $stats -Previous @($previous.Departments) -MinUsers $config.MinUsers) }

$lines = [Collections.Generic.List[string]]::new()
$lines.Add("# 部門別の利用状況サマリー（$($refresh.ToString('yyyy-MM-dd')) 時点、直近 28 日）")
$lines.Add('')
$lines.Add("集計は、部門別の公開用 CSV から作っています。個人の情報は含みません。利用者が $($config.MinUsers) 人に満たない部門は、順位に含めません。")
$lines.Add('')
$lines.Add('## 利用部門の上位 3（プロンプト数）')
$lines.Add('')
$lines.Add('| 順位 | 部門 | 利用者数 | 利用のあった人数 | プロンプト数 | 1 人あたり |')
$lines.Add('| --- | --- | --- | --- | --- | --- |')
for ($i = 0; $i -lt $ranking.Count; $i++) {
    $r = $ranking[$i]
    $lines.Add("| $($i + 1) | $($r.Department) | $($r.Users) | $($r.ActiveUsers) | $($r.TotalPrompts) | $($r.PromptsPerUser) |")
}
$lines.Add('')
$lines.Add('## 前回から急に伸びた部門')
$lines.Add('')
if ($null -eq $previous) {
    $lines.Add('前回の集計がないため、比較できません。次回以降の実行で、この項目が出ます。')
} else {
    $span = ($refresh - [datetime]$previous.RefreshDate).Days
    $lines.Add("前回（$(([datetime]$previous.RefreshDate).ToString('yyyy-MM-dd'))）との比較です。")
    if ($span -lt 28) { $lines.Add("※ 前回から $span 日しか空いていません。直近 28 日の範囲が重なるため、差は小さく出ます。") }
    $lines.Add('')
    if ($surge.Count -eq 0) { $lines.Add('該当する部門はありません（前回が 10 プロンプト未満の部門は、比較から除いています）。') }
    else {
        $lines.Add('| 部門 | 前回 | 今回 | 伸び率 |')
        $lines.Add('| --- | --- | --- | --- |')
        foreach ($s in $surge) { $lines.Add("| $($s.Department) | $($s.Previous) | $($s.Current) | $([Math]::Round($s.GrowthRate * 100, 1))% |") }
    }
}
if ($small.Count -gt 0) {
    $lines.Add('')
    $lines.Add("利用者が $($config.MinUsers) 人に満たない部門が $($small.Count) 件あり、順位と比較から除いています。")
}
$lines.Add('')
$lines.Add('## 全部門の集計')
$lines.Add('')
$lines.Add('| 部門 | 利用者数 | 利用のあった人数 | プロンプト数 | 1 人あたり | 1 人あたりの利用日数 |')
$lines.Add('| --- | --- | --- | --- | --- | --- |')
foreach ($s in ($stats | Where-Object { $_.Users -ge $config.MinUsers } | Sort-Object TotalPrompts -Descending)) {
    $lines.Add("| $($s.Department) | $($s.Users) | $($s.ActiveUsers) | $($s.TotalPrompts) | $($s.PromptsPerUser) | $($s.ActiveDaysPerUser) |")
}

$stamp = $refresh.ToString('yyyy-MM-dd')
$markdownPath = Join-Path $OutputDirectory "department-summary-$stamp.md"
[IO.File]::WriteAllText($markdownPath, (($lines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))
$snapshotPath = Join-Path $OutputDirectory "department-stats-$stamp.json"
[IO.File]::WriteAllText($snapshotPath, ([ordered]@{ RefreshDate = $stamp; Departments = $stats } | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
[pscustomobject]@{ Summary = $markdownPath; Snapshot = $snapshotPath; Departments = $stats.Count; Top = @($ranking | ForEach-Object { $_.Department }); Surge = @($surge | ForEach-Object { $_.Department }); ComparedWithPrevious = ($null -ne $previous) }
