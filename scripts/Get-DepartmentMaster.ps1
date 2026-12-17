#Requires -Version 5.1
<#
.SYNOPSIS
Microsoft Graph から Copilot ライセンスの購入・割当数と、ライセンス保有者の所属一覧（UserPrincipalName, Department）を一括取得する。
.DESCRIPTION
-Apply なし（既定）: 設定と出力先の確認だけを行う（サインインも Graph の呼び出しも保存もしない）。
-Apply あり:
  1. subscribedSkus（Graph v1.0）から対象ライセンス（既定は Microsoft_365_Copilot）の購入数・割当済・未割当を集計し、個人情報を含まない output/summary/license-summary.json と license-summary.md を保存する。
  2. users（Graph v1.0）のページング一括取得（$select=userPrincipalName,department&$top=999）で、1 人ずつの API 呼び出しを行わずにライセンス保有者の UPN と所属を一括取得し、data/dept-master.csv を作成する。
既存の所属一覧ファイルがある場合は、-Force がない限り上書きしない。
-UseExistingConsent を付けると、既にテナントで同意済みのスコープ（引数なし Connect-MgGraph と同等）で接続する。
.EXAMPLE
.\scripts\Get-DepartmentMaster.ps1
.EXAMPLE
.\scripts\Get-DepartmentMaster.ps1 -Apply -Force
.EXAMPLE
.\scripts\Get-DepartmentMaster.ps1 -Apply -Force -UseExistingConsent -EmptyDepartmentLabel "Not Found"
.LINK
https://learn.microsoft.com/ja-jp/graph/api/subscribedsku-list
.LINK
https://learn.microsoft.com/ja-jp/graph/filter-query-parameter
#>
[CmdletBinding()]
param(
    [switch]$Apply,
    [string]$OutputPath,
    [switch]$Force,
    [string[]]$SkuPartNumber,
    [switch]$AllUsers,
    [string]$EmptyDepartmentLabel,
    [switch]$UseExistingConsent,
    [switch]$DisconnectFirst,
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'Common.psm1')

$config = Get-ReportConfig -Path $ConfigPath
if ([string]::IsNullOrWhiteSpace($OutputPath)) { $OutputPath = $config.MasterPath }
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([IO.Path]::GetExtension($OutputPath) -ine '.csv') { throw 'OutputPath の拡張子は .csv にしてください。' }

$targetSkus = if ($PSBoundParameters.ContainsKey('SkuPartNumber') -and @($SkuPartNumber).Count -gt 0) {
    @($SkuPartNumber | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
} else {
    @($config.CopilotSkuPartNumbers)
}
if (-not $AllUsers -and $targetSkus.Count -eq 0) {
    throw '対象ライセンス（SkuPartNumber または config.json の copilotSkuPartNumbers）を 1 つ以上指定するか、-AllUsers を指定してください。'
}

$effectiveEmptyLabel = if ($PSBoundParameters.ContainsKey('EmptyDepartmentLabel')) { $EmptyDepartmentLabel.Trim() } else { $config.EmptyDepartmentLabel }
if ($effectiveEmptyLabel -match '[@<>:"/\\|?*\x00-\x1f]') {
    throw 'EmptyDepartmentLabel に使えない文字が含まれています。'
}

if (-not $Apply) {
    $scopeMode = if ($UseExistingConsent -or $config.DirectoryScopes.Count -eq 0) { '既存の同意済みスコープ' } else { ($config.DirectoryScopes -join ', ') }
    Write-Information ("設定を確認しました（対象 SKU: {0}、出力先: {1}、スコープ指定: {2}）。取得するには -Apply を付けてください。" -f ($(if ($AllUsers) { '全ユーザー' } else { $targetSkus -join ', ' }), $OutputPath, $scopeMode)) -InformationAction Continue
    return [pscustomobject]@{
        State = 'DryRun'
        OutputPath = $OutputPath
        TargetSkus = $(if ($AllUsers) { @('*') } else { $targetSkus })
        EmptyDepartmentLabel = $effectiveEmptyLabel
    }
}

if ((Test-Path -LiteralPath $OutputPath -PathType Leaf) -and -not $Force) {
    throw '出力先の所属一覧ファイルが、すでにあります。上書きするには -Force を付けてください。'
}
$masterDirectory = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $masterDirectory -PathType Container)) { [void](New-Item -ItemType Directory -Path $masterDirectory) }
$summaryDirectory = Join-Path $config.DataDirectory 'summary'
if (-not (Test-Path -LiteralPath $summaryDirectory -PathType Container)) { [void](New-Item -ItemType Directory -Path $summaryDirectory) }

$useExisting = [bool]($UseExistingConsent -or $config.UseExistingConsent -or $config.DirectoryScopes.Count -eq 0)
$scopesToRequest = if ($useExisting) { @() } else { @($config.DirectoryScopes) }
$accountHint = Get-ConfiguredAccountHint -Purpose 'Master' -ConfigPath $ConfigPath
[void](Connect-ReportGraph -Config $config -Scopes $scopesToRequest -DisconnectFirst:$DisconnectFirst -UseExistingConsent:$useExisting -AccountHint $accountHint)

# 1. ライセンス情報（subscribedSkus）の取得と集計
$skuStats = [Collections.Generic.List[object]]::new()
$matchedSkuIds = [Collections.Generic.List[string]]::new()
if (-not $AllUsers) {
    $skuResponse = Invoke-ReportGraphRequest -Uri '/subscribedSkus?$select=skuId,skuPartNumber,capabilityStatus,consumedUnits,prepaidUnits'
    if ($skuResponse.Status -ne 200) {
        throw "ライセンス情報（subscribedSkus）の取得に失敗しました（HTTP $($skuResponse.Status)）。LicenseAssignment.Read.All または Organization.Read.All / Directory.Read.All の権限を確認してください。"
    }
    $allSkus = @($skuResponse.Json['value'])
    foreach ($wanted in $targetSkus) {
        $matchesForWanted = @($allSkus | Where-Object { $null -ne $_ -and [string]$_['skuPartNumber'] -ieq $wanted })
        foreach ($sku in $matchesForWanted) {
            $rawId = [string]$sku['skuId']
            $parsedGuid = [guid]::Empty
            if (-not [guid]::TryParse($rawId, [ref]$parsedGuid)) {
                throw "取得した skuId の形式が正しくありません: $wanted"
            }
            $guidText = $parsedGuid.ToString('D')
            if (-not ($matchedSkuIds | Where-Object { $_ -ieq $guidText })) {
                $matchedSkuIds.Add($guidText)
            }
            $prepaid = $sku['prepaidUnits']
            $enabled = if ($null -ne $prepaid -and $null -ne $prepaid['enabled']) { [int]$prepaid['enabled'] } else { 0 }
            $suspended = if ($null -ne $prepaid -and $null -ne $prepaid['suspended']) { [int]$prepaid['suspended'] } else { 0 }
            $warning = if ($null -ne $prepaid -and $null -ne $prepaid['warning']) { [int]$prepaid['warning'] } else { 0 }
            $consumed = if ($null -ne $sku['consumedUnits']) { [int]$sku['consumedUnits'] } else { 0 }
            $available = [Math]::Max(0, $enabled - $consumed)
            $rate = if ($enabled -gt 0) { [Math]::Round(($consumed / $enabled) * 100, 1) } else { 0 }
            $skuStats.Add([pscustomobject][ordered]@{
                SkuPartNumber = [string]$sku['skuPartNumber']
                SkuId = $guidText
                CapabilityStatus = [string]$sku['capabilityStatus']
                EnabledUnits = $enabled
                ConsumedUnits = $consumed
                AvailableUnits = $available
                WarningUnits = $warning
                SuspendedUnits = $suspended
                AssignmentRatePercent = $rate
            })
        }
    }
    if ($matchedSkuIds.Count -eq 0) {
        throw ("対象の Copilot ライセンス（{0}）がテナントに見つかりませんでした。config.json の copilotSkuPartNumbers または -SkuPartNumber を確認してください。" -f ($targetSkus -join ', '))
    }
}

# 2. 対象ユーザーの UPN と Department をページング一括取得（1 人ずつの呼び出しは行わない）
$departmentByUpn = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
$canonicalUpn = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
$queries = if ($AllUsers) {
    @('/users?$select=userPrincipalName,department&$top=999')
} else {
    @(foreach ($skuGuid in $matchedSkuIds) {
        $filterExpr = [uri]::EscapeDataString("assignedLicenses/any(s:s/skuId eq $skuGuid)")
        '/users?$filter=' + $filterExpr + '&$select=userPrincipalName,department&$top=999'
    })
}

$pageCount = 0
foreach ($initialUri in $queries) {
    $nextUri = $initialUri
    while ($nextUri) {
        if ($nextUri.StartsWith('https://')) {
            $parsedNext = [uri]$nextUri
            if ($parsedNext.Host -cne 'graph.microsoft.com' -or -not $parsedNext.AbsolutePath.StartsWith('/v1.0/users')) {
                throw '想定外のページ送りの宛先です。'
            }
        }
        $userResp = Invoke-ReportGraphRequest -Uri $nextUri
        if ($userResp.Status -ne 200) {
            throw "ユーザー所属一覧（users）の取得に失敗しました（HTTP $($userResp.Status)）。User.Read.All または Directory.Read.All の権限を確認してください。"
        }
        $pageCount++
        foreach ($u in @($userResp.Json['value'])) {
            if ($null -eq $u) { continue }
            $upn = ([string]$u['userPrincipalName']).Trim()
            if ([string]::IsNullOrWhiteSpace($upn)) { continue }
            $dept = ([string]$u['department']).Trim()
            if ([string]::IsNullOrWhiteSpace($dept) -and $effectiveEmptyLabel) {
                $dept = $effectiveEmptyLabel
            }
            if (-not $canonicalUpn.ContainsKey($upn)) {
                $canonicalUpn[$upn] = $upn
                $departmentByUpn[$upn] = $dept
            } elseif ([string]::IsNullOrWhiteSpace($departmentByUpn[$upn]) -and -not [string]::IsNullOrWhiteSpace($dept)) {
                $departmentByUpn[$upn] = $dept
            }
        }
        $nextUri = [string]$userResp.Json['@odata.nextLink']
    }
}

if ($canonicalUpn.Count -eq 0) {
    throw '条件に一致するユーザーが 0 件でした。ライセンス割り当て状況を確認してください。'
}

# 3. 所属一覧 CSV の原子的書き出しと検証
$sortedKeys = @($canonicalUpn.Keys | Sort-Object)
$csvLines = [Collections.ArrayList]::new($sortedKeys.Count)
$withDepartment = 0
$emptyDepartment = 0
foreach ($k in $sortedKeys) {
    $deptVal = $departmentByUpn[$k]
    if ([string]::IsNullOrWhiteSpace($deptVal)) { $emptyDepartment++ } else { $withDepartment++ }
    [void]$csvLines.Add((ConvertTo-CsvLine -Cells @($canonicalUpn[$k], $deptVal)))
}
$masterHeaders = @('UserPrincipalName', 'Department')
$masterBytes = ConvertTo-Utf8BomBytes -Text (New-CsvText -Headers $masterHeaders -Lines $csvLines)
Write-VerifiedCsv -Path $OutputPath -Bytes $masterBytes -Headers $masterHeaders -ExpectedRows $sortedKeys.Count -Overwrite:$Force

# 4. 個人情報を含まないライセンス集計の保存（JSON / Markdown）
$licenseJsonPath = ''
$licenseMdPath = ''
if (-not $AllUsers -and $skuStats.Count -gt 0) {
    $stamp = (Get-Date).ToString('yyyy-MM-dd')
    $licensePayload = [ordered]@{
        RetrievedAt = (Get-Date).ToString('s')
        Date = $stamp
        LicensedUserCount = $sortedKeys.Count
        WithDepartmentCount = $withDepartment
        EmptyDepartmentCount = $emptyDepartment
        GraphPagesFetched = $pageCount
        Skus = $skuStats.ToArray()
    }
    $licenseJsonPath = Join-Path $summaryDirectory 'license-summary.json'
    [IO.File]::WriteAllText($licenseJsonPath, ([pscustomobject]$licensePayload | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))

    $mdLines = [Collections.Generic.List[string]]::new()
    $mdLines.Add("# ライセンス割り当て状況（$stamp 時点）")
    $mdLines.Add('')
    $mdLines.Add('| ライセンス（SKU） | 状態 | 有効数 | 割り当て済み | 未割り当て | 割り当て率 |')
    $mdLines.Add('| --- | --- | --- | --- | --- | --- |')
    foreach ($s in $skuStats) {
        $mdLines.Add("| $($s.SkuPartNumber) | $($s.CapabilityStatus) | $($s.EnabledUnits) | $($s.ConsumedUnits) | $($s.AvailableUnits) | $($s.AssignmentRatePercent)% |")
    }
    $mdLines.Add('')
    $mdLines.Add("- 取得した対象ユーザー数: $($sortedKeys.Count) 名（部門あり: $withDepartment 名、部門空欄: $emptyDepartment 名、API ページ取得回数: $pageCount 回）")
    $licenseMdPath = Join-Path $summaryDirectory 'license-summary.md'
    [IO.File]::WriteAllText($licenseMdPath, (($mdLines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))
}

[pscustomobject]@{
    State = 'Succeeded'
    MasterPath = $OutputPath
    UserCount = $sortedKeys.Count
    WithDepartmentCount = $withDepartment
    EmptyDepartmentCount = $emptyDepartment
    GraphPagesFetched = $pageCount
    LicenseSummaryJson = $licenseJsonPath
    LicenseSummaryMarkdown = $licenseMdPath
    Skus = $skuStats.ToArray()
}
