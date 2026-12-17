#Requires -Version 5.1
<#
.SYNOPSIS
Microsoft 365 Copilot のユーザー別利用状況レポート（直近 28 日、Graph v1.0）を取得し、現行 CSV の 20 列・列順で保存する。
.DESCRIPTION
-Apply なしでは、列対応表と設定の確認だけを行う（サインイン、Graph の呼び出し、保存はしない）。
-Apply で、実行者本人のブラウザーサインイン（Connect-MgGraph）を行い、取得して保存する。
既存のファイルは、-Force がない限り上書きしない。配置（SharePoint）はしない。
.EXAMPLE
.\scripts\Get-CopilotReport.ps1
.EXAMPLE
.\scripts\Get-CopilotReport.ps1 -Apply
.EXAMPLE
.\scripts\Get-CopilotReport.ps1 -Apply -OutputPath .\output\copilot-d28.csv -Force
.LINK
https://learn.microsoft.com/ja-jp/microsoft-365/copilot/extensibility/api/admin-settings/reports/copilotreportroot-getmicrosoft365copilotusageuserdetail
#>
[CmdletBinding()]
param(
    [switch]$Apply,
    [string]$OutputPath,
    [switch]$Force,
    [string]$ConfigPath,
    [switch]$DisconnectFirst
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1')

$columns = Get-ExportColumns
if (-not $Apply) {
    Write-Information '列対応表を確認しました（20 列）。サインイン、取得、保存はしていません。取得するには -Apply を付けてください。' -InformationAction Continue
    return
}

$config = Get-ReportConfig -Path $ConfigPath
if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = Join-Path $config.DataDirectory 'copilot-usage-user-detail-d28.csv' }
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([IO.Path]::GetExtension($OutputPath) -ine '.csv') { throw 'OutputPath の拡張子は .csv にしてください。' }
if ((Test-Path -LiteralPath $OutputPath) -and -not $Force) {
    throw '出力先のファイルが、すでにあります。上書きするには -Force を付けてください。'
}
$outputDirectory = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outputDirectory -PathType Container)) { [void](New-Item -ItemType Directory -Path $outputDirectory) }

$accountHint = Get-ConfiguredAccountHint -Purpose 'Report' -ConfigPath $ConfigPath
[void](Connect-ReportGraph -Config $config -Scopes @('Reports.Read.All') -DisconnectFirst:$DisconnectFirst -AccountHint $accountHint)
$response = Invoke-ReportGraphRequest -Uri "/copilot/reports/getMicrosoft365CopilotUsageUserDetail(period='D28')"
if ($response.Status -eq 403) {
    throw 'レポートの取得が拒否されました（HTTP 403）。現在サインイン中のアカウントに閲覧ロール（Exchange 管理者、レポート閲覧者など）がありません。対象アカウントでサインインし直すか、.env の COPILOT_REPORT_ACCOUNT を設定して再実行してください。'
}
if ($response.Status -ne 200) {
    throw "レポートの取得に失敗しました（HTTP $($response.Status)）。ロール（レポート閲覧者など）と、管理者の同意を確認してください。"
}
if ([string]::IsNullOrWhiteSpace($response.Text)) { throw 'Graph から、空の応答が返りました。' }

$table = ConvertTo-ExportTable -Table (Read-CsvTable -Text $response.Text) -Columns $columns
$headers = @($columns.name)
if ($table.Rows.Count -eq 0) { throw 'レポートに、利用者の行がありません。' }
if ($table.Rows[0][[Array]::IndexOf($table.Headers, 'User Principal Name')] -notmatch '@') {
    Write-Warning 'UPN が実名ではありません。レポートの匿名化の設定が有効の可能性があります（手順書の「レポートの匿名化の設定」を参照）。所属との突合はできません。'
}
Write-VerifiedCsv -Path $OutputPath -Bytes (Get-CsvBytesFromTable -Headers $headers -Rows $table.Rows) -Headers $headers -ExpectedRows $table.Rows.Count -Overwrite:$Force
[pscustomobject]@{ OutputPath = $OutputPath; UserCount = $table.Rows.Count; ColumnCount = 20; Period = 'D28'; ApiVersion = 'v1.0' }
