#Requires -Version 5.1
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
Import-Module (Join-Path $PSScriptRoot 'Common.psm1')

$config = Get-ReportConfig -Path $ConfigPath
if ([string]::IsNullOrWhiteSpace($ReportsDirectory)) { $ReportsDirectory = Join-Path $config.DataDirectory 'department-reports' }
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) { $OutputDirectory = Join-Path $config.DataDirectory 'summary' }
if (-not (Test-Path -LiteralPath $ReportsDirectory -PathType Container)) {
    throw "部門別の公開用 CSV のフォルダーがありません: $ReportsDirectory。先に Publish-DepartmentReports.ps1 -Apply -PrepareOnly を実行してください。"
}

$columns = Get-ExportColumns
$publicHeaders = Get-PublicHeaders -Columns $columns
$promptIndex = [Array]::IndexOf($publicHeaders, 'Prompts submitted for All Apps')
$daysIndex = [Array]::IndexOf($publicHeaders, 'Active Usage Days for All Apps')
$lastIndex = [Array]::IndexOf($publicHeaders, 'Last Activity Date')
$refreshIndex = [Array]::IndexOf($publicHeaders, 'Report Refresh Date')
$departmentIndex = [Array]::IndexOf($publicHeaders, 'Department')
$totals = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
$refreshDate = $null
foreach ($file in Get-ChildItem -LiteralPath $ReportsDirectory -Filter 'copilot-usage-user-detail-d28.csv' -Recurse -File) {
    $table = Read-CsvTable -Path $file.FullName
    Assert-TableHeaders -Table $table -ExpectedHeaders $publicHeaders
    foreach ($row in $table.Rows) {
        $department = $row[$departmentIndex]
        $entry = $totals[$department]
        if ($null -eq $entry) { $entry = [long[]]::new(4); $totals[$department] = $entry }
        $promptText = $row[$promptIndex]
        $daysText = $row[$daysIndex]
        $p = $(if ($promptText.Length -gt 0 -and $promptText.Length -lt 10) { [long]$promptText } else { 0 })
        $d = $(if ($daysText.Length -gt 0 -and $daysText.Length -lt 10) { [long]$daysText } else { 0 })
        $entry[0]++; $entry[1] += $p; $entry[2] += $d
        if ($p -gt 0 -or $row[$lastIndex].Length -gt 0) { $entry[3]++ }
    }
    if ($null -eq $refreshDate -and $table.Rows.Count -gt 0) { $refreshDate = $table.Rows[0][$refreshIndex] }
}
if ($totals.Count -eq 0) { throw '部門別の公開用 CSV に、行がありません。' }
$refresh = [datetime]::MinValue
if (-not [datetime]::TryParse([string]$refreshDate, [ref]$refresh)) { throw 'Report Refresh Date を読み取れません。' }
$stats = @(foreach ($department in ($totals.Keys | Sort-Object)) {
    $entry = $totals[$department]
    New-DepartmentStat -Department $department -Users ([int]$entry[0]) -ActiveUsers ([int]$entry[3]) -Prompts $entry[1] -Days $entry[2]
})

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

$licenseSummaryPath = Join-Path $OutputDirectory 'license-summary.json'
$licenseInfo = $null
if (Test-Path -LiteralPath $licenseSummaryPath -PathType Leaf) {
    try {
        $licenseInfo = Get-Content -LiteralPath $licenseSummaryPath -Raw -Encoding UTF8 | ConvertFrom-Json
    } catch {
        $licenseInfo = $null
    }
}

$lines = [Collections.Generic.List[string]]::new()
$lines.Add("# 部門別の利用状況サマリー（$($refresh.ToString('yyyy-MM-dd')) 時点、直近 28 日）")
$lines.Add('')
$lines.Add("集計は、部門別の公開用 CSV から作っています。個人の情報は含みません。利用者が $($config.MinUsers) 人に満たない部門は、順位に含めません。")
if ($null -ne $licenseInfo -and @($licenseInfo.Skus).Count -gt 0) {
    $lines.Add('')
    $lines.Add('## ライセンスの割り当て状況')
    $lines.Add('')
    $lines.Add('| ライセンス（SKU） | 有効数 | 割り当て済み | 未割り当て | 割り当て率 |')
    $lines.Add('| --- | --- | --- | --- | --- |')
    foreach ($ls in @($licenseInfo.Skus)) {
        $lines.Add("| $($ls.SkuPartNumber) | $($ls.EnabledUnits) | $($ls.ConsumedUnits) | $($ls.AvailableUnits) | $($ls.AssignmentRatePercent)% |")
    }
}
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

# サーバー不要の単一 HTML（スクリプトも外部への通信もなし）。ダブルクリックで開ける。個人の情報は含まない。
$encode = { param($value) [Net.WebUtility]::HtmlEncode([string]$value) }
$html = [Text.StringBuilder]::new()
[void]$html.AppendLine('<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8">')
[void]$html.AppendLine('<meta http-equiv="Content-Security-Policy" content="default-src ''none''; style-src ''unsafe-inline''">')
[void]$html.AppendLine("<title>部門別の利用状況サマリー（$stamp）</title>")
[void]$html.AppendLine('<style>body{font-family:"Yu Gothic UI","Meiryo",sans-serif;margin:2rem auto;max-width:960px;color:#1b1b1b;padding:0 1rem}table{border-collapse:collapse;width:100%;margin:.5rem 0 1.5rem}th,td{border:1px solid #c8c8c8;padding:.4rem .6rem;text-align:left}th{background:#f0f4fa}td.n{text-align:right}.cards{display:flex;gap:1rem;flex-wrap:wrap}.card{border:1px solid #c8c8c8;border-radius:8px;padding:.8rem 1rem;min-width:200px;background:#fafcff}.card b{font-size:1.3rem}.note{color:#555;font-size:.9rem}</style></head><body>')
[void]$html.AppendLine("<h1>部門別の利用状況サマリー</h1><p class=""note"">$stamp 時点、直近 28 日。部門別の公開用 CSV から作成。個人の情報は含みません。利用者が $($config.MinUsers) 人に満たない部門は、順位と比較に含めません。</p>")
if ($null -ne $licenseInfo -and @($licenseInfo.Skus).Count -gt 0) {
    [void]$html.AppendLine('<h2>ライセンスの割り当て状況</h2><table><tr><th>ライセンス（SKU）</th><th>有効数</th><th>割り当て済み</th><th>未割り当て</th><th>割り当て率</th></tr>')
    foreach ($ls in @($licenseInfo.Skus)) {
        [void]$html.AppendLine("<tr><td>$(& $encode $ls.SkuPartNumber)</td><td class=""n"">$($ls.EnabledUnits)</td><td class=""n"">$($ls.ConsumedUnits)</td><td class=""n"">$($ls.AvailableUnits)</td><td class=""n"">$($ls.AssignmentRatePercent)%</td></tr>")
    }
    [void]$html.AppendLine('</table>')
}
[void]$html.AppendLine('<h2>利用部門の上位 3</h2><div class="cards">')
for ($i = 0; $i -lt $ranking.Count; $i++) {
    $r = $ranking[$i]
    [void]$html.AppendLine("<div class=""card""><div>第 $($i + 1) 位</div><b>$(& $encode $r.Department)</b><div>プロンプト数 $($r.TotalPrompts)（利用者 $($r.Users) 人、1 人あたり $($r.PromptsPerUser)）</div></div>")
}
[void]$html.AppendLine('</div><h2>前回から急に伸びた部門</h2>')
if ($null -eq $previous) { [void]$html.AppendLine('<p>前回の集計がないため、比較できません。次回以降の実行で表示されます。</p>') }
elseif ($surge.Count -eq 0) { [void]$html.AppendLine('<p>該当する部門はありません（前回が 10 プロンプト未満の部門は、比較から除いています）。</p>') }
else {
    [void]$html.AppendLine('<table><tr><th>部門</th><th>前回</th><th>今回</th><th>伸び率</th></tr>')
    foreach ($s in $surge) { [void]$html.AppendLine("<tr><td>$(& $encode $s.Department)</td><td class=""n"">$($s.Previous)</td><td class=""n"">$($s.Current)</td><td class=""n"">$([Math]::Round($s.GrowthRate * 100, 1))%</td></tr>") }
    [void]$html.AppendLine('</table>')
}
[void]$html.AppendLine('<h2>全部門の集計</h2><table><tr><th>部門</th><th>利用者数</th><th>利用のあった人数</th><th>プロンプト数</th><th>1 人あたり</th><th>1 人あたりの利用日数</th></tr>')
foreach ($s in ($stats | Where-Object { $_.Users -ge $config.MinUsers } | Sort-Object TotalPrompts -Descending)) {
    [void]$html.AppendLine("<tr><td>$(& $encode $s.Department)</td><td class=""n"">$($s.Users)</td><td class=""n"">$($s.ActiveUsers)</td><td class=""n"">$($s.TotalPrompts)</td><td class=""n"">$($s.PromptsPerUser)</td><td class=""n"">$($s.ActiveDaysPerUser)</td></tr>")
}
[void]$html.AppendLine('</table>')
if ($small.Count -gt 0) { [void]$html.AppendLine("<p class=""note"">利用者が $($config.MinUsers) 人に満たない部門が $($small.Count) 件あり、順位と比較から除いています。</p>") }
[void]$html.AppendLine('</body></html>')
$htmlPath = Join-Path $OutputDirectory "department-summary-$stamp.html"
[IO.File]::WriteAllText($htmlPath, $html.ToString(), [Text.UTF8Encoding]::new($true))
[pscustomobject]@{
    Summary = $markdownPath; Html = $htmlPath; Snapshot = $snapshotPath; Departments = $stats.Count
    Top = @($ranking | ForEach-Object { $_.Department }); Surge = @($surge | ForEach-Object { $_.Department })
    Ranking = @($ranking | ForEach-Object { [pscustomobject]@{ Department = $_.Department; Users = $_.Users; TotalPrompts = $_.TotalPrompts; PromptsPerUser = $_.PromptsPerUser } })
    SurgeDetail = @($surge); SmallDepartments = $small.Count; ComparedWithPrevious = ($null -ne $previous)
    DepartmentStats = @($stats)
}
