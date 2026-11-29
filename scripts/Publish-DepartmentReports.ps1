#Requires -Version 7.2
<#
.SYNOPSIS
所属の一覧と突合して部門別の公開用 CSV を作り、検査のうえ SharePoint へ配置する。
.DESCRIPTION
-Apply なし: 読み取りだけで検査する（ファイルの作成、サインイン、配置はしない）。
-Apply -PrepareOnly: ローカルに、部門別 CSV と隔離 CSV を作り、検査する（サインインしない）。
-Apply: 上に加えて、実行者本人のサインインで SharePoint に配置し、内容を読み戻して確認する。
公開用 CSV は、表示名と UPN の列を外し、部門と匿名 ID（SHA-256 と固定の塩による仮名化）を加える。再識別を完全に防ぐものではない。
隔離 CSV には、元の個人情報が含まれる。output/quarantine を、共有・アップロードしないこと。
共有の設定は変更しない。
.EXAMPLE
.\scripts\Publish-DepartmentReports.ps1
.EXAMPLE
.\scripts\Publish-DepartmentReports.ps1 -Apply -PrepareOnly
.EXAMPLE
.\scripts\Publish-DepartmentReports.ps1 -Apply
.LINK
https://learn.microsoft.com/ja-jp/graph/api/driveitem-put-content
.LINK
https://learn.microsoft.com/ja-jp/graph/permissions-selected-overview
#>
[CmdletBinding()]
param(
    [switch]$Apply,
    [switch]$PrepareOnly,
    [string]$InputPath,
    [string]$MasterPath,
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1') -Force

$FileName = 'copilot-usage-user-detail-d28.csv'

if ($PrepareOnly -and -not $Apply) { throw '-PrepareOnly は、-Apply と一緒に指定してください。' }
$config = Get-ReportConfig -Path $ConfigPath
if ([string]::IsNullOrWhiteSpace($InputPath)) { $InputPath = Join-Path $config.DataDirectory $FileName }
if ([string]::IsNullOrWhiteSpace($MasterPath)) { $MasterPath = $config.MasterPath }
foreach ($path in @($InputPath, $MasterPath)) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "入力ファイルがありません: $path" }
}
$columns = Get-ExportColumns
$sourceHeaders = @($columns.name)
$publicHeaders = @($sourceHeaders | Where-Object { $_ -cnotin @('Display Name', 'User Principal Name') }) + @('Department', 'Anonymous ID')
$source = @(Read-ReportCsv $InputPath $sourceHeaders)
$master = @(Read-ReportCsv $MasterPath @('UserPrincipalName', 'Department'))
if ($source.Count -eq 0 -or $master.Count -eq 0) { throw '取得したレポートと所属の一覧は、空にできません。' }
if (@($source | Where-Object { $_.'Report Period' -ne '28' }).Count -gt 0) { throw '期間が 28 日以外のデータが含まれています。' }

$publicDirectory = Join-Path $config.DataDirectory 'department-reports'
$privateDirectory = Join-Path $config.DataDirectory 'quarantine'
$saltPath = Join-Path $privateDirectory 'anonymous-id-salt.bin'
$summaryPath = Join-Path $privateDirectory 'department-publish-result.json'
$lock = $null
$phase = 'Preparation'
$summary = [ordered]@{ State = 'Preparing'; InputRows = $source.Count; QuarantineCount = 0; Departments = @(); Uploads = @() }

function Invoke-PublishGraph {
    param([string]$Path, [string]$Method = 'GET', $Body, [string]$InputFilePath, [string]$ContentType, [int[]]$Expected = @(200))
    if ($Path.StartsWith('https://')) {
        $uri = [uri]$Path
        if ($uri.Host -cne 'graph.microsoft.com' -or
            -not [uri]::UnescapeDataString($uri.AbsolutePath).StartsWith("/v1.0/sites/$($script:SelectedSiteId)/")) {
            throw '想定外のページ送りの宛先です。'
        }
    } elseif (-not $Path.StartsWith('/sites/')) { throw '要求は、選んだサイトの配下に限ります。' }
    $response = Invoke-ReportGraphRequest -Uri $Path -Method $Method -Body $Body -InputFilePath $InputFilePath -ContentType $ContentType
    if ($response.Status -notin $Expected) {
        throw "Graph の $Method が失敗しました（HTTP $($response.Status)）。別の ID や、広げたスコープへの切り替えはしません。"
    }
    $response
}

function Get-ReportChildren {
    param([string]$Path)
    $items = [Collections.Generic.List[object]]::new()
    $next = $Path + '/children?$select=id,name,folder,file,parentReference&$top=200'
    while ($next) {
        $response = Invoke-PublishGraph $next
        foreach ($item in $response.Json.value) { $items.Add($item) }
        $next = $response.Json['@odata.nextLink']
    }
    $items.ToArray()
}

try {
    if ($Apply) {
        foreach ($directory in @($privateDirectory, $publicDirectory)) {
            if (-not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
        }
        $lock = [IO.File]::Open((Join-Path $privateDirectory 'department-publish.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
    }
    # 塩は一度だけ作り、実行 OS ユーザーだけが復号できる形（DPAPI）で保存する。削除すると、匿名 ID が変わる。
    if (Test-Path -LiteralPath $saltPath -PathType Leaf) {
        $saltBytes = [Security.Cryptography.ProtectedData]::Unprotect([IO.File]::ReadAllBytes($saltPath), $null, [Security.Cryptography.DataProtectionScope]::CurrentUser)
    } elseif ($Apply) {
        $saltBytes = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)
        $protected = [Security.Cryptography.ProtectedData]::Protect($saltBytes, $null, [Security.Cryptography.DataProtectionScope]::CurrentUser)
        $stream = [IO.File]::Open($saltPath, 'CreateNew', 'Write', 'None')
        try { $stream.Write($protected) } finally { $stream.Dispose() }
    } else {
        $saltBytes = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)   # 検査だけの一時的な塩（保存しない）
    }
    if ($saltBytes.Length -ne 32) { throw '保存されている塩の長さが正しくありません。' }
    $salt = [Convert]::ToBase64String($saltBytes)
    $plan = Get-DepartmentPlan $source $master $publicHeaders $salt
    $summary.QuarantineCount = $plan.Quarantine.Count
    if ($Apply) {
        $quarantineHeaders = $sourceHeaders + @('QuarantineReason')
        Write-VerifiedCsv -Path (Join-Path $privateDirectory 'copilot-usage-user-detail-d28-quarantine.csv') `
            -Bytes (Get-CsvBytes @($plan.Quarantine.ToArray()) $quarantineHeaders) -Headers $quarantineHeaders `
            -ExpectedRows $plan.Quarantine.Count -Overwrite
    }
    $files = [Collections.Generic.List[object]]::new()
    $phase = 'PrivacyGate'
    foreach ($department in @($plan.Departments.Keys | Sort-Object)) {
        if ($department -match '[<>:"/\\|?*\x00-\x1f]' -or $department -match '[. ]$' -or
            $department -match '^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)' -or $department.Length -gt 120) {
            throw '部門名がフォルダー名として安全ではありません。公開を停止します。'
        }
        $rows = @($plan.Departments[$department].ToArray())
        $bytes = Get-CsvBytes $rows $publicHeaders
        Assert-PublicReport $rows $publicHeaders $plan.Identifiers ([Text.Encoding]::UTF8.GetString($bytes))
        $files.Add([pscustomobject]@{
            Department = $department; Rows = $rows.Count; Bytes = $bytes
            Path = Join-Path (Join-Path $publicDirectory $department) $FileName
            Hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
        })
    }
    $summary.Departments = @($files | Select-Object Department, Rows)
    $publicCount = 0
    foreach ($file in $files) { $publicCount += $file.Rows }
    if ($publicCount + $plan.Quarantine.Count -ne $source.Count) { throw '入力、公開用、隔離の件数が一致しません。' }
    if (-not $Apply) {
        [pscustomobject]@{ State = 'ValidatedDryRun'; InputRows = $source.Count; QuarantineCount = $plan.Quarantine.Count; Departments = $summary.Departments }
        return
    }
    foreach ($file in $files) {
        $directory = Split-Path -Parent $file.Path
        if (-not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
        Write-VerifiedCsv -Path $file.Path -Bytes $file.Bytes -Headers $publicHeaders -ExpectedRows $file.Rows -Identifiers $plan.Identifiers -Overwrite
    }
    $summary.State = 'Prepared'
    if ($PrepareOnly) {
        [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        [pscustomobject]$summary
        return
    }

    $phase = 'SignIn'
    if ([string]::IsNullOrWhiteSpace($config.SiteUrl) -or $config.SiteUrl -match 'contoso\.sharepoint\.com') {
        throw 'config.json の siteUrl に、配置先のサイトの URL を書いてください。'
    }
    [void](Connect-ReportGraph -Config $config -Scopes $config.UploadScopes)

    $phase = 'SitePreflight'
    $siteUri = [uri]$config.SiteUrl
    $siteRef = "/sites/$($siteUri.Host):$($siteUri.AbsolutePath.TrimEnd('/'))"
    $script:SelectedSiteId = ''
    $lookup = Invoke-ReportGraphRequest -Uri ($siteRef + '?$select=id,webUrl')
    if ($lookup.Status -ne 200) { throw "配置先のサイトを取得できません（HTTP $($lookup.Status)）。サイトへの付与（Sites.Selected の場合）と、書き込み権限を確認してください。" }
    if ($lookup.Json.webUrl.TrimEnd('/') -ine $config.SiteUrl.TrimEnd('/')) { throw '取得したサイトが、config.json の siteUrl と一致しません。' }
    $script:SelectedSiteId = [string]$lookup.Json.id
    $siteBase = '/sites/' + [uri]::EscapeDataString($script:SelectedSiteId)
    $drive = (Invoke-PublishGraph ($siteBase + '/drive?$select=id,webUrl')).Json
    if (-not $drive.id) { throw '配置先のサイトに、既定のドキュメント ライブラリがありません。' }
    $driveBase = $siteBase + '/drive'
    $rootItems = @(Get-ReportChildren ($driveBase + '/root'))
    $targets = [Collections.Generic.List[object]]::new()
    foreach ($file in $files) {
        $found = @($rootItems | Where-Object { $_.name -ieq $file.Department })
        if ($found.Count -gt 1 -or ($found.Count -eq 1 -and -not $found[0].ContainsKey('folder'))) {
            throw '部門フォルダーが、複数あるか、フォルダーではありません。'
        }
        $targets.Add([pscustomobject]@{ Report = $file; Folder = $(if ($found.Count -eq 1) { $found[0] } else { $null }) })
    }

    $phase = 'Upload'
    foreach ($target in $targets) {
        $file = $target.Report
        if ($null -eq $target.Folder) {
            $target.Folder = (Invoke-PublishGraph ($driveBase + '/root/children') 'POST' `
                -Body @{ name = $file.Department; folder = @{}; '@microsoft.graph.conflictBehavior' = 'fail' } -Expected @(201)).Json
        }
        $folderBase = $driveBase + '/items/' + [uri]::EscapeDataString($target.Folder.id)
        $existing = @(Get-ReportChildren $folderBase | Where-Object { $_.name -ieq $FileName })
        if ($existing.Count -gt 1 -or ($existing.Count -eq 1 -and -not $existing[0].ContainsKey('file'))) {
            throw '固定名の CSV が、複数あるか、ファイルではありません。'
        }
        if ((Get-FileHash -LiteralPath $file.Path -Algorithm SHA256).Hash -cne $file.Hash) { throw '検査のあとに、公開用 CSV が変更されました。' }
        # 固定名で、既存の ID に上書きする。同じ入力で再実行しても、ファイル数は増えない。
        $contentPath = if ($existing.Count -eq 1) { $driveBase + '/items/' + [uri]::EscapeDataString($existing[0].id) + '/content' }
                       else { $folderBase + ':/' + $FileName + ':/content' }
        $uploaded = (Invoke-PublishGraph $contentPath 'PUT' -InputFilePath $file.Path -ContentType 'text/csv' -Expected @(200, 201)).Json
        $summary.Uploads += [pscustomobject][ordered]@{ Department = $file.Department; Rows = $file.Rows; Status = 'UploadedUnverified'; ItemId = $uploaded.id; Replaced = ($existing.Count -eq 1) }
        [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        $published = @(Get-ReportChildren $folderBase | Where-Object { $_.name -ieq $FileName })
        if ($published.Count -ne 1 -or $published[0].id -cne $uploaded.id -or ($existing.Count -eq 1 -and $uploaded.id -cne $existing[0].id)) {
            throw '配置後の確認に失敗しました（ファイルが 1 件でないか、ID が変わりました）。'
        }
        $download = Join-Path $privateDirectory ('.remote-verify-' + [guid]::NewGuid().ToString('N') + '.tmp')
        try {
            Invoke-MgGraphRequest -Method GET -Uri ("https://graph.microsoft.com/v1.0$driveBase/items/" + [uri]::EscapeDataString($uploaded.id) + '/content') -OutputFilePath $download
            if ((Get-FileHash -LiteralPath $download -Algorithm SHA256).Hash -cne $file.Hash) { throw '配置した内容が、検査済みの CSV と一致しません。' }
        } finally { if (Test-Path -LiteralPath $download) { Remove-Item -LiteralPath $download } }
        $summary.Uploads[-1].Status = 'Verified'
    }
    $summary.State = 'Published'
    [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
    [pscustomobject]$summary
} catch {
    $summary.State = 'Failed'
    $summary['FailedPhase'] = $phase
    if ($Apply -and $null -ne $lock) {
        [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
    }
    throw
} finally {
    $salt = $null
    $saltBytes = $null
    if ($null -ne $lock) { $lock.Dispose() }
}
