#Requires -Version 5.1
<#
.SYNOPSIS
所属の一覧と突合して部門別の公開用 CSV を作り、検査のうえ SharePoint へ配置する。
.DESCRIPTION
-Apply なし: 読み取りだけで検査する（ファイルの作成、サインイン、配置はしない）。
-Apply -PrepareOnly（または publishMode が prepareOnly）: ローカルに、部門別 CSV と隔離 CSV を作り、検査する（サインインしない）。
-Apply（publishMode が graph）: 上に加えて、実行者本人のサインインで SharePoint に配置し、内容を読み戻して確認する。
-Apply（publishMode が localFolder）: 上に加えて、localPublishDirectory（OneDrive・SharePoint の同期フォルダーなど）の部門フォルダーへ配置する。Graph には接続しない。
入力は、sourceMode が localCsv（または、入力フォルダーに CSV がある auto）なら、管理センターの CSV（余分な列があってもよい）。graph なら、Get-CopilotReport.ps1 の出力。
所属の一覧は、部門名の表記（大文字小文字）をそのまま出力に使う。突合だけ、大文字小文字を区別しない。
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
    [string]$ConfigPath,
    [ValidateSet('auto', 'graph', 'localCsv')][string]$SourceMode,
    [ValidateSet('auto', 'graph', 'localFolder', 'prepareOnly')][string]$PublishMode,
    [switch]$DisconnectFirst
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1')

$FileName = 'copilot-usage-user-detail-d28.csv'

if ($PrepareOnly -and -not $Apply) { throw '-PrepareOnly は、-Apply と一緒に指定してください。' }
$config = Get-ReportConfig -Path $ConfigPath
$sourceInfo = Resolve-SourceMode -Config $config -Override $SourceMode -InputCsvPath $InputPath
$InputPath = $sourceInfo.InputPath
if ($SourceMode -and $SourceMode -ne 'auto') { $sourceInfo.Mode = $SourceMode }
$resolvedPublishMode = if ($PrepareOnly) { 'prepareOnly' } else { Resolve-PublishMode -Config $config -Override $PublishMode }
if ([string]::IsNullOrWhiteSpace($MasterPath)) { $MasterPath = $config.MasterPath }
foreach ($path in @($InputPath, $MasterPath)) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "入力ファイルがありません: $path" }
}
$columns = Get-ExportColumns
$sourceHeaders = @($columns.name)
$publicHeaders = Get-PublicHeaders -Columns $columns
$source = Import-ReportSourceTable -Path $InputPath -Columns $columns
$master = Read-DepartmentMaster -Path $MasterPath
if ($source.Rows.Count -eq 0 -or $master.Count -eq 0) { throw '取得したレポートと所属の一覧は、空にできません。' }

$publicDirectory = Join-Path $config.DataDirectory 'department-reports'
$privateDirectory = Join-Path $config.DataDirectory 'quarantine'
$saltPath = Join-Path $privateDirectory 'anonymous-id-salt.bin'
$summaryPath = Join-Path $privateDirectory 'department-publish-result.json'
$lock = $null
$phase = 'Preparation'
$summary = [ordered]@{
    State = 'Preparing'; SourceMode = $sourceInfo.Mode; PublishMode = $resolvedPublishMode
    InputRows = $source.Rows.Count; PublicRows = 0; QuarantineCount = 0; Departments = @(); Uploads = @()
}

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
        foreach ($item in @($response.Json['value'])) {
            if ($null -ne $item) { $items.Add($item) }
        }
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
        $saltBytes = New-RandomBytes -Length 32
        $protected = [Security.Cryptography.ProtectedData]::Protect($saltBytes, $null, [Security.Cryptography.DataProtectionScope]::CurrentUser)
        $stream = [IO.File]::Open($saltPath, 'CreateNew', 'Write', 'None')
        try { $stream.Write($protected, 0, $protected.Length) } finally { $stream.Dispose() }
    } else {
        $saltBytes = New-RandomBytes -Length 32   # 検査だけの一時的な塩（保存しない）
    }
    if ($saltBytes.Length -ne 32) { throw '保存されている塩の長さが正しくありません。' }
    $salt = [Convert]::ToBase64String($saltBytes)
    $plan = Get-DepartmentPlanTable -Source $source -MasterUpn $master.Upn -MasterDepartment $master.Department -PublicHeaders $publicHeaders -Salt $salt
    $summary.QuarantineCount = $plan.Quarantine.Count
    $validDepartments = [Collections.Generic.HashSet[string]]::new([string[]]@($master.Department | Where-Object { $_ -ne '' }), [StringComparer]::OrdinalIgnoreCase)
    if ($Apply) {
        $quarantineHeaders = $sourceHeaders + @('QuarantineReason')
        Write-VerifiedCsv -Path (Join-Path $privateDirectory 'copilot-usage-user-detail-d28-quarantine.csv') `
            -Bytes (ConvertTo-Utf8BomBytes -Text (New-CsvText -Headers $quarantineHeaders -Lines $plan.Quarantine)) -Headers $quarantineHeaders `
            -ExpectedRows $plan.Quarantine.Count -Overwrite
    }
    $files = [Collections.Generic.List[object]]::new()
    $phase = 'PrivacyGate'
    foreach ($department in @($plan.Departments.Keys | Sort-Object)) {
        if ($department -match '[<>:"/\\|?*\x00-\x1f]' -or $department -match '[. ]$' -or
            $department -match '^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)' -or $department.Length -gt 120) {
            throw '部門名がフォルダー名として安全ではありません。公開を停止します。'
        }
        $lines = $plan.Departments[$department]
        $text = New-CsvText -Headers $publicHeaders -Lines $lines
        Assert-PublicCsvText -Text $text -Headers $publicHeaders -ExpectedRows $lines.Count -Identifiers $plan.Identifiers -ValidDepartments $validDepartments
        $bytes = ConvertTo-Utf8BomBytes -Text $text
        $files.Add([pscustomobject]@{
            Department = $department; Rows = $lines.Count; Bytes = $bytes
            Path = Join-Path (Join-Path $publicDirectory $department) $FileName
            Hash = Get-Sha256Hex -Bytes $bytes
        })
    }
    $summary.Departments = @($files | Select-Object Department, Rows)
    $publicCount = 0
    foreach ($file in $files) { $publicCount += $file.Rows }
    $summary.PublicRows = $publicCount
    if ($publicCount + $plan.Quarantine.Count -ne $source.Rows.Count) { throw '入力、公開用、隔離の件数が一致しません。' }
    if (-not $Apply) {
        [pscustomobject]@{ State = 'ValidatedDryRun'; SourceMode = $sourceInfo.Mode; PublishMode = $resolvedPublishMode; InputRows = $source.Rows.Count
            PublicRows = $publicCount; QuarantineCount = $plan.Quarantine.Count; Departments = $summary.Departments }
        return
    }
    foreach ($file in $files) {
        $directory = Split-Path -Parent $file.Path
        if (-not (Test-Path -LiteralPath $directory)) { [void](New-Item -ItemType Directory -Path $directory) }
        Write-VerifiedCsv -Path $file.Path -Bytes $file.Bytes -Headers $publicHeaders -ExpectedRows $file.Rows -Overwrite
    }
    $summary.State = 'Prepared'
    if ($resolvedPublishMode -eq 'prepareOnly') {
        [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        [pscustomobject]$summary
        return
    }

    if ($resolvedPublishMode -eq 'localFolder') {
        $phase = 'LocalPublish'
        $target = $config.LocalPublishDirectory
        if ([string]::IsNullOrWhiteSpace($target)) { throw 'config.json の localPublishDirectory に、同期フォルダーのパスを書いてください。' }
        if (-not (Test-Path -LiteralPath $target -PathType Container)) { throw "localPublishDirectory が見つかりません: $target。フォルダーを作ってから、再実行してください。" }
        $resolvedTarget = (Resolve-Path -LiteralPath $target).Path.TrimEnd('\')
        $blocked = @($privateDirectory, $config.InputDirectory) | ForEach-Object { [IO.Path]::GetFullPath($_).TrimEnd('\') }
        foreach ($path in $blocked) {
            if ($resolvedTarget -ieq $path -or $resolvedTarget.StartsWith($path + '\', [StringComparison]::OrdinalIgnoreCase)) {
                throw 'localPublishDirectory に、隔離フォルダーまたは入力フォルダーは指定できません。'
            }
        }
        foreach ($file in $files) {
            $uploaded = Publish-LocalReportFile -Directory $resolvedTarget -Department $file.Department -FileName $FileName -Bytes $file.Bytes `
                -Headers $publicHeaders -ExpectedRows $file.Rows -Identifiers $plan.Identifiers -ValidDepartments $validDepartments -ContentAlreadyAsserted
            $summary.Uploads += [pscustomobject][ordered]@{ Department = $file.Department; Rows = $file.Rows; Status = $uploaded.Status; ItemId = ''; Replaced = $uploaded.Replaced }
        }
        $summary.State = 'Published'
        [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        [pscustomobject]$summary
        return
    }

    $phase = 'SignIn'
    if ([string]::IsNullOrWhiteSpace($config.SiteUrl) -or $config.SiteUrl -match 'contoso\.sharepoint\.com') {
        throw 'config.json の siteUrl に、配置先のサイトの URL を書いてください。'
    }
    $accountHint = Get-ConfiguredAccountHint -Purpose 'Publish' -ConfigPath $ConfigPath
    [void](Connect-ReportGraph -Config $config -Scopes $config.UploadScopes -DisconnectFirst:$DisconnectFirst -AccountHint $accountHint)

    $phase = 'SitePreflight'
    $siteUri = [uri]$config.SiteUrl
    $siteRef = "/sites/$($siteUri.Host):$($siteUri.AbsolutePath.TrimEnd('/'))"
    $script:SelectedSiteId = ''
    $lookup = Invoke-ReportGraphRequest -Uri ($siteRef + '?$select=id,webUrl')
    if ($lookup.Status -ne 200) { throw "配置先のサイトを取得できません（HTTP $($lookup.Status)）。サイトへの付与（Sites.Selected の場合）と、書き込み権限を確認してください。" }
    if (([string]$lookup.Json['webUrl']).TrimEnd('/') -ine $config.SiteUrl.TrimEnd('/')) { throw '取得したサイトが、config.json の siteUrl と一致しません。' }
    $script:SelectedSiteId = [string]$lookup.Json['id']
    $siteBase = '/sites/' + [uri]::EscapeDataString($script:SelectedSiteId)
    $drive = (Invoke-PublishGraph ($siteBase + '/drive?$select=id,webUrl')).Json
    if (-not $drive['id']) { throw '配置先のサイトに、既定のドキュメント ライブラリがありません。' }
    $driveBase = $siteBase + '/drive'
    $rootItems = @(Get-ReportChildren ($driveBase + '/root'))
    $targets = [Collections.Generic.List[object]]::new()
    foreach ($file in $files) {
        $found = @($rootItems | Where-Object { $_['name'] -ieq $file.Department })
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
        $folderBase = $driveBase + '/items/' + [uri]::EscapeDataString([string]$target.Folder['id'])
        $existing = @(Get-ReportChildren $folderBase | Where-Object { $_['name'] -ieq $FileName })
        if ($existing.Count -gt 1 -or ($existing.Count -eq 1 -and -not $existing[0].ContainsKey('file'))) {
            throw '固定名の CSV が、複数あるか、ファイルではありません。'
        }
        if ((Get-FileSha256Hex -LiteralPath $file.Path) -cne $file.Hash) { throw '検査のあとに、公開用 CSV が変更されました。' }
        # 固定名で、既存の ID に上書きする。同じ入力で再実行しても、ファイル数は増えない。
        $contentPath = if ($existing.Count -eq 1) { $driveBase + '/items/' + [uri]::EscapeDataString([string]$existing[0]['id']) + '/content' }
                       else { $folderBase + ':/' + $FileName + ':/content' }
        $uploaded = (Invoke-PublishGraph $contentPath 'PUT' -InputFilePath $file.Path -ContentType 'text/csv' -Expected @(200, 201)).Json
        $uploadedId = [string]$uploaded['id']
        $summary.Uploads += [pscustomobject][ordered]@{ Department = $file.Department; Rows = $file.Rows; Status = 'UploadedUnverified'; ItemId = $uploadedId; Replaced = ($existing.Count -eq 1) }
        [IO.File]::WriteAllText($summaryPath, ($summary | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        $published = @(Get-ReportChildren $folderBase | Where-Object { $_['name'] -ieq $FileName })
        if ($published.Count -ne 1 -or [string]$published[0]['id'] -cne $uploadedId -or ($existing.Count -eq 1 -and $uploadedId -cne [string]$existing[0]['id'])) {
            throw '配置後の確認に失敗しました（ファイルが 1 件でないか、ID が変わりました）。'
        }
        $download = Join-Path $privateDirectory ('.remote-verify-' + [guid]::NewGuid().ToString('N') + '.tmp')
        try {
            Invoke-MgGraphRequest -Method GET -Uri ("https://graph.microsoft.com/v1.0$driveBase/items/" + [uri]::EscapeDataString($uploadedId) + '/content') -OutputFilePath $download
            if ((Get-FileSha256Hex -LiteralPath $download) -cne $file.Hash) { throw '配置した内容が、検査済みの CSV と一致しません。' }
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
