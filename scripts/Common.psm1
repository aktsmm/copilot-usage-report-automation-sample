#Requires -Version 5.1
# 共通関数。設定の読み込み、Graph への接続と呼び出し（再試行つき）、CSV の読み書きと検査、部門別の振り分け、集計。
# トークンの値は、この中で取得も保存もしない（Microsoft Graph PowerShell SDK が管理する）。
# 5 万行を超えるデータでも数秒で終わるように、大きなデータは、行ごとのオブジェクトではなく、文字列の配列（テーブル）で扱う。
Set-StrictMode -Version Latest
Add-Type -AssemblyName Microsoft.VisualBasic
$script:IsWindowsHost = ($PSVersionTable.PSEdition -eq 'Desktop' -or [bool](Get-Variable -Name IsWindows -ValueOnly -ErrorAction SilentlyContinue))
if ($script:IsWindowsHost) {
    Add-Type -AssemblyName System.Security
}
if ($PSVersionTable.PSEdition -eq 'Desktop') {
    $ps51SysModules = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\Modules'
    $userDocs = [Environment]::GetFolderPath('MyDocuments')
    $ps51UserModules = if ($userDocs) { Join-Path $userDocs 'WindowsPowerShell\Modules' } else { '' }
    $existingPaths = @(($env:PSModulePath -split ';') | Where-Object { $_ -and $_ -notmatch '[\\/]PowerShell[\\/][6-9]' })
    $normalizedPaths = [Collections.Generic.List[string]]::new()
    foreach ($candidate in @($ps51UserModules, $ps51SysModules) + $existingPaths) {
        if ($candidate -and -not ($normalizedPaths | Where-Object { $_ -ieq $candidate })) {
            $normalizedPaths.Add($candidate)
        }
    }
    $env:PSModulePath = ($normalizedPaths -join ';')
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch { }
}
try {
    $utf8NoBom = [Text.UTF8Encoding]::new($false)
    $global:OutputEncoding = $utf8NoBom
    if ([Environment]::UserInteractive -or [Console]::IsOutputRedirected) {
        [Console]::OutputEncoding = $utf8NoBom
    }
} catch { }

$script:GraphHost = 'graph.microsoft.com'

function Get-Sha256Hex {
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes)
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($Bytes))
    }
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '')
    } finally {
        $sha.Dispose()
    }
}

function Get-FileSha256Hex {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$LiteralPath)
    $resolved = (Resolve-Path -LiteralPath $LiteralPath).Path
    $stream = [IO.File]::OpenRead($resolved)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '')
    } finally {
        $sha.Dispose()
        $stream.Dispose()
    }
}

function New-RandomBytes {
    [CmdletBinding()]
    param([int]$Length = 32)
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        return , [Security.Cryptography.RandomNumberGenerator]::GetBytes($Length)
    }
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $buffer = [byte[]]::new($Length)
        $rng.GetBytes($buffer)
        return , $buffer
    } finally {
        $rng.Dispose()
    }
}

function Move-VerifiedFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Source,
        [Parameter(Mandatory)][string]$Destination,
        [switch]$Overwrite
    )
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        [IO.File]::Move($Source, $Destination, [bool]$Overwrite)
        return
    }
    if (-not $Overwrite -or -not (Test-Path -LiteralPath $Destination -PathType Leaf)) {
        [IO.File]::Move($Source, $Destination)
        return
    }
    try {
        [IO.File]::Replace($Source, $Destination, $null, $true)
    } catch {
        Move-Item -LiteralPath $Source -Destination $Destination -Force
    }
}

function ConvertTo-HashtableRecursive {
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [Collections.IDictionary]) {
        $table = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($key in $InputObject.Keys) {
            $table[[string]$key] = ConvertTo-HashtableRecursive $InputObject[$key]
        }
        return $table
    }
    if ($InputObject -is [Collections.IEnumerable] -and $InputObject -isnot [string]) {
        $list = [Collections.Generic.List[object]]::new()
        foreach ($item in $InputObject) {
            $list.Add((ConvertTo-HashtableRecursive $item))
        }
        return , $list.ToArray()
    }
    return $InputObject
}

function ConvertFrom-JsonToHashtable {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    if ($PSVersionTable.PSVersion.Major -ge 7) {
        return ($Text | ConvertFrom-Json -AsHashtable -Depth 30)
    }
    Add-Type -AssemblyName System.Web.Extensions
    $serializer = [Web.Script.Serialization.JavaScriptSerializer]::new()
    $serializer.MaxJsonLength = [int]::MaxValue
    $serializer.RecursionLimit = 64
    return (ConvertTo-HashtableRecursive ($serializer.DeserializeObject($Text)))
}

function Get-RepoRoot { Split-Path -Parent $PSScriptRoot }

function Resolve-RepoPath {
    param([Parameter(Mandatory)][string]$Path)
    $Path = [Environment]::ExpandEnvironmentVariables($Path)
    if ([IO.Path]::IsPathRooted($Path)) { return $Path }
    [IO.Path]::GetFullPath((Join-Path (Get-RepoRoot) $Path))
}

function ConvertTo-SourceMode {
    param([string]$Value)
    switch ($Value.Trim().ToLowerInvariant()) {
        'auto' { 'auto' } 'graph' { 'graph' } 'localcsv' { 'localCsv' }
        default { throw 'sourceMode は、auto、graph、localCsv のどれかにしてください。' }
    }
}

function ConvertTo-PublishMode {
    param([string]$Value)
    switch ($Value.Trim().ToLowerInvariant()) {
        'auto' { 'auto' } 'graph' { 'graph' } 'localfolder' { 'localFolder' } 'prepareonly' { 'prepareOnly' }
        default { throw 'publishMode は、auto、graph、localFolder、prepareOnly のどれかにしてください。' }
    }
}

function ConvertTo-MasterSourceMode {
    param([string]$Value)
    switch ($Value.Trim().ToLowerInvariant()) {
        'localcsv' { 'localCsv' } 'graph' { 'graph' }
        default { throw 'masterSourceMode は、localCsv または graph にしてください。' }
    }
}

function Get-ReportConfig {
    [CmdletBinding()]
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { $Path = Join-Path (Get-RepoRoot) 'config.json' }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "設定ファイルがありません: $Path。config.sample.json をコピーして config.json を作り、値を書き換えてください。"
    }
    $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    $get = { param($name, $default) $p = $raw.PSObject.Properties[$name]; if ($null -ne $p -and $null -ne $p.Value -and "$($p.Value)" -ne '') { $p.Value } else { $default } }
    $getArray = {
        param($name, [string[]]$default)
        $p = $raw.PSObject.Properties[$name]
        if ($null -eq $p -or $null -eq $p.Value) { return , $default }
        return , [string[]]@($p.Value | ForEach-Object { [string]$_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    }
    $tenantId = [string](& $get 'tenantId' '')
    if ($tenantId -eq '00000000-0000-0000-0000-000000000000') { $tenantId = '' }
    $minUsers = [int](& $get 'minUsers' 3)
    if ($minUsers -lt 1) { throw 'minUsers は 1 以上にしてください。' }
    $sourceMode = ConvertTo-SourceMode ([string](& $get 'sourceMode' 'auto'))
    $publishMode = ConvertTo-PublishMode ([string](& $get 'publishMode' 'auto'))
    $masterSourceMode = ConvertTo-MasterSourceMode ([string](& $get 'masterSourceMode' 'localCsv'))
    $localDirectory = ([string](& $get 'localPublishDirectory' '')).Trim()
    if ($localDirectory) { $localDirectory = Resolve-RepoPath $localDirectory }
    $emptyDeptLabel = ([string](& $get 'emptyDepartmentLabel' '')).Trim()
    if ($emptyDeptLabel -match '[@<>:"/\\|?*\x00-\x1f]') {
        throw 'emptyDepartmentLabel に使えない文字が含まれています。'
    }
    [pscustomobject]@{
        TenantId     = $tenantId
        SiteUrl      = [string](& $get 'siteUrl' '')
        UploadScopes = @(& $getArray 'uploadScopes' @('Files.ReadWrite.All'))
        DirectoryScopes = @(& $getArray 'directoryScopes' @('User.Read.All', 'LicenseAssignment.Read.All'))
        CopilotSkuPartNumbers = @(& $getArray 'copilotSkuPartNumbers' @('Microsoft_365_Copilot'))
        EmptyDepartmentLabel = $emptyDeptLabel
        MasterSourceMode = $masterSourceMode
        UseExistingConsent = [bool](& $get 'useExistingConsent' $false)
        DataDirectory = Resolve-RepoPath ([string](& $get 'dataDirectory' './output'))
        MasterPath   = Resolve-RepoPath ([string](& $get 'masterPath' './data/dept-master.csv'))
        MinUsers     = $minUsers
        SourceMode   = $sourceMode
        InputDirectory = Resolve-RepoPath ([string](& $get 'inputDirectory' './input'))
        PublishMode  = $publishMode
        LocalPublishDirectory = $localDirectory
        DisableWam   = [bool](& $get 'disableWam' $true)
    }
}

function Get-LatestInputCsv {
    <#
    .SYNOPSIS
    入力フォルダーにある、最新の CSV（更新日時が新しいもの。管理センターの生ファイル名のままでよい）を返す。なければ $null。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Directory)
    if (-not (Test-Path -LiteralPath $Directory -PathType Container)) { return $null }
    Get-ChildItem -LiteralPath $Directory -Filter '*.csv' -File |
        Sort-Object @{ Expression = 'LastWriteTimeUtc'; Descending = $true }, @{ Expression = 'Name'; Descending = $true } | Select-Object -First 1
}

function Resolve-SourceMode {
    <#
    .SYNOPSIS
    取得元（graph または localCsv）と、入力 CSV のパスを決める。auto は、入力フォルダーに CSV があれば localCsv、なければ graph。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Config, [string]$Override, [string]$InputCsvPath)
    if ($InputCsvPath) {
        if (-not (Test-Path -LiteralPath $InputCsvPath -PathType Leaf)) { throw "入力 CSV がありません: $InputCsvPath" }
        return [pscustomobject]@{ Mode = 'localCsv'; InputPath = (Resolve-Path -LiteralPath $InputCsvPath).Path }
    }
    $mode = if ($Override) { ConvertTo-SourceMode $Override } else { $Config.SourceMode }
    $latest = Get-LatestInputCsv -Directory $Config.InputDirectory
    if ($mode -eq 'auto') { $mode = if ($null -ne $latest) { 'localCsv' } else { 'graph' } }
    if ($mode -eq 'localCsv') {
        if ($null -eq $latest) { throw '入力フォルダーに CSV がありません。管理センターからダウンロードした CSV を、入力フォルダー（既定は ./input）に入れてください。' }
        return [pscustomobject]@{ Mode = 'localCsv'; InputPath = $latest.FullName }
    }
    [pscustomobject]@{ Mode = 'graph'; InputPath = (Join-Path $Config.DataDirectory 'copilot-usage-user-detail-d28.csv') }
}

function Resolve-PublishMode {
    <#
    .SYNOPSIS
    配置先（graph、localFolder、prepareOnly）を決める。auto は、localPublishDirectory があれば localFolder、siteUrl があれば graph、どちらもなければ prepareOnly。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Config, [string]$Override)
    $mode = if ($Override) { ConvertTo-PublishMode $Override } else { $Config.PublishMode }
    if ($mode -ne 'auto') { return $mode }
    if ($Config.LocalPublishDirectory) { return 'localFolder' }
    if ($Config.SiteUrl -and $Config.SiteUrl -notmatch 'contoso\.sharepoint\.com') { return 'graph' }
    'prepareOnly'
}

function Get-ExportColumns {
    [CmdletBinding()]
    param([string]$Path = (Join-Path (Get-RepoRoot) 'data/export-column-map.json'))
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "列対応表がありません: $Path" }
    $columns = @((Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json).exportColumns)
    if ($columns.Count -ne 20 -or @($columns.name | Select-Object -Unique).Count -ne 20) {
        throw '列対応表は、重複のない 20 列である必要があります。'
    }
    for ($i = 0; $i -lt 20; $i++) {
        if ($columns[$i].n -ne ($i + 1) -or [string]::IsNullOrWhiteSpace($columns[$i].name) -or
            @($columns[$i].candidates).Count -eq 0 -or
            @($columns[$i].candidates | Where-Object { [string]::IsNullOrWhiteSpace($_) }).Count -gt 0) {
            throw "列対応表の $($i + 1) 番目が正しくありません。"
        }
    }
    $columns
}

function Get-PublicHeaders {
    <#
    .SYNOPSIS
    公開用 CSV の 20 列（表示名と UPN を外した 18 列、Department、Anonymous ID）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object[]]$Columns)
    @(@($Columns.name) | Where-Object { $_ -cnotin @('Display Name', 'User Principal Name') }) + @('Department', 'Anonymous ID')
}

function Get-DotEnvMap {
    [CmdletBinding()]
    param([string]$ConfigPath)
    $candidates = [Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
        $cfgDir = Split-Path -Parent ([IO.Path]::GetFullPath($ConfigPath))
        if ($cfgDir) { $candidates.Add((Join-Path $cfgDir '.env')) }
    }
    $candidates.Add((Join-Path (Get-RepoRoot) '.env'))
    $map = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($envFile in $candidates) {
        if (-not (Test-Path -LiteralPath $envFile -PathType Leaf)) { continue }
        foreach ($rawLine in [IO.File]::ReadAllLines($envFile, [Text.Encoding]::UTF8)) {
            $line = $rawLine.TrimStart([char]0xFEFF).Trim()
            if ($line.Length -eq 0 -or $line.StartsWith('#')) { continue }
            $eq = $line.IndexOf('=')
            if ($eq -le 0) { continue }
            $key = $line.Substring(0, $eq).Trim()
            $val = $line.Substring($eq + 1).Trim()
            if (($val.StartsWith('"') -and $val.EndsWith('"')) -or ($val.StartsWith("'") -and $val.EndsWith("'"))) {
                if ($val.Length -ge 2) { $val = $val.Substring(1, $val.Length - 2).Trim() }
            }
            if (-not $map.ContainsKey($key)) { $map[$key] = $val }
        }
        break
    }
    return $map
}

function Get-ConfiguredAccountHint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Master', 'Report', 'Publish')][string]$Purpose,
        [string]$ConfigPath
    )
    $varName = switch ($Purpose) {
        'Master'  { 'COPILOT_MASTER_ACCOUNT' }
        'Report'  { 'COPILOT_REPORT_ACCOUNT' }
        'Publish' { 'COPILOT_PUBLISH_ACCOUNT' }
    }
    $value = [string][Environment]::GetEnvironmentVariable($varName)
    if ([string]::IsNullOrWhiteSpace($value)) {
        $dotEnv = Get-DotEnvMap -ConfigPath $ConfigPath
        if ($dotEnv.ContainsKey($varName)) { $value = [string]$dotEnv[$varName] }
    }
    $value = $value.Trim()
    if ($value.Length -eq 0) { return '' }
    if ($value -notmatch '^[^\s"''<>@]+@[^\s"''<>@]+\.[^\s"''<>@]+$') {
        throw "アカウント指定（$varName）の形式が正しくありません。メールアドレス（UPN）を設定するか、空欄にしてください。"
    }
    return $value
}

function Test-GraphScopeSatisfied {
    param([string]$RequestedScope, [string[]]$GrantedScopes)
    if ($GrantedScopes -contains $RequestedScope) { return $true }
    switch ($RequestedScope) {
        'User.Read.All' { return [bool]($GrantedScopes | Where-Object { $_ -in @('User.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All') }) }
        'LicenseAssignment.Read.All' { return [bool]($GrantedScopes | Where-Object { $_ -in @('LicenseAssignment.ReadWrite.All', 'Organization.Read.All', 'Organization.ReadWrite.All', 'Directory.Read.All', 'Directory.ReadWrite.All') }) }
        default { return $false }
    }
}

function Connect-ReportGraph {
    <#
    .SYNOPSIS
    実行者本人のブラウザーサインインで Microsoft Graph に接続し、必要なスコープが付いていることを確認する。
    -DisconnectFirst で、既存の接続（トークン）を捨ててからサインインする（取得と配置で、アカウントを切り替えるとき）。
    -AccountHint（または環境変数 / .env）がある場合:
      ・すでに同じアカウントと必要なスコープで接続済みなら、再サインインを省略する。
      ・別のアカウントで接続中なら、自動で切断してから LoginHint 付きでサインインする。
    -UseExistingConsent を付けると、-Scopes を指定せず既に同意済みのスコープでサインインする。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Config,
        [AllowEmptyCollection()][string[]]$Scopes = @(),
        [switch]$DisconnectFirst,
        [switch]$UseExistingConsent,
        [string]$AccountHint = ''
    )
    if (-not (Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) {
        throw 'Microsoft Graph PowerShell SDK がありません。Install-Module Microsoft.Graph.Authentication -Scope CurrentUser を実行してください。'
    }
    $effectiveScopes = @($Scopes | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $hint = $AccountHint.Trim()

    $existing = $null
    try { $existing = Get-MgContext -ErrorAction SilentlyContinue } catch { $existing = $null }
    $existingAccount = if ($null -ne $existing -and $null -ne $existing.PSObject.Properties['Account']) { ([string]$existing.Account).Trim() } else { '' }

    $mustDisconnect = [bool]$DisconnectFirst
    if (-not $mustDisconnect -and $hint -and $existingAccount -and ($existingAccount -ine $hint)) {
        $mustDisconnect = $true
    }

    if (-not $mustDisconnect -and $hint -and $existingAccount -and ($existingAccount -ieq $hint)) {
        $tenantOk = (-not $Config.TenantId) -or ($existing.TenantId -eq $Config.TenantId)
        $scopesOk = $true
        if (-not $UseExistingConsent -and $effectiveScopes.Count -gt 0) {
            $grantedExisting = @($existing.Scopes)
            $missingExisting = @($effectiveScopes | Where-Object { -not (Test-GraphScopeSatisfied -RequestedScope $_ -GrantedScopes $grantedExisting) })
            $scopesOk = ($missingExisting.Count -eq 0)
        }
        if ($tenantOk -and $scopesOk) {
            return $existing
        }
    }

    if ($mustDisconnect -and (Get-Command Disconnect-MgGraph -ErrorAction SilentlyContinue)) {
        try { [void](Disconnect-MgGraph -ErrorAction Stop) } catch { Write-Verbose '切断する接続は、ありませんでした。' }
    }
    $wam = $Config.PSObject.Properties['DisableWam']
    if ($null -ne $wam -and $wam.Value -and (Get-Command Set-MgGraphOption -ErrorAction SilentlyContinue)) {
        try { Set-MgGraphOption -DisableLoginByWAM $true -ErrorAction Stop } catch { Write-Verbose 'WAM の無効化は、この SDK のバージョンでは使えません。' }
    }
    $connect = @{ NoWelcome = $true; ErrorAction = 'Stop' }
    if (-not $UseExistingConsent -and $effectiveScopes.Count -gt 0) {
        $connect.Scopes = $effectiveScopes
    }
    if ($Config.TenantId) { $connect.TenantId = $Config.TenantId }
    if ($hint) {
        $connectCmd = Get-Command Connect-MgGraph -ErrorAction SilentlyContinue
        if ($null -ne $connectCmd -and $null -ne $connectCmd.Parameters -and $connectCmd.Parameters.ContainsKey('LoginHint')) {
            $connect.LoginHint = $hint
        }
    }
    try { Connect-MgGraph @connect | Out-Null }
    catch {
        throw ("サインインに失敗しました: {0} 「管理者の承認が必要」の画面で止まった場合は、アプリへの管理者の同意がありません（docs/permissions.md の「管理者が同意する方法」を参照）。" -f $_.Exception.Message)
    }
    $context = Get-MgContext
    if ($Config.TenantId -and $context.TenantId -ne $Config.TenantId) {
        throw '接続したテナントが、config.json の tenantId と一致しません。'
    }
    $signedInAccount = if ($null -ne $context -and $null -ne $context.PSObject.Properties['Account']) { ([string]$context.Account).Trim() } else { '' }
    if ($hint -and $signedInAccount -and ($signedInAccount -ine $hint)) {
        if (Get-Command Disconnect-MgGraph -ErrorAction SilentlyContinue) {
            try { [void](Disconnect-MgGraph -ErrorAction SilentlyContinue) } catch { }
        }
        throw '環境変数または .env で指定されたアカウントと異なるアカウントでサインインされました。アカウント設定を確認して再実行してください。'
    }
    if (-not $UseExistingConsent -and $effectiveScopes.Count -gt 0) {
        $granted = @($context.Scopes)
        $missing = @($effectiveScopes | Where-Object { -not (Test-GraphScopeSatisfied -RequestedScope $_ -GrantedScopes $granted) })
        if ($missing.Count -gt 0) {
            throw ("必要なスコープが付いていません: {0}。管理者の同意が必要な可能性があります（手順書の「管理者が同意する」を参照）。" -f ($missing -join ', '))
        }
    }
    $context
}

function Invoke-ReportGraphRequest {
    <#
    .SYNOPSIS
    Graph を呼び出す。429 と 5xx（502 を含む）は、Retry-After または指数的な待ち時間で再試行する。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Uri,
        [string]$Method = 'GET',
        $Body,
        [string]$InputFilePath,
        [string]$ContentType,
        [int]$MaxAttempts = 5,
        [int]$InitialDelaySeconds = 2
    )
    if ($Uri -notmatch '^https://') { $Uri = "https://$script:GraphHost/v1.0$Uri" }
    if (([uri]$Uri).Host -cne $script:GraphHost) { throw 'Graph 以外の宛先には送信しません。' }
    $supportsSkipHttpErrorCheck = $false
    $mgCmd = Get-Command Invoke-MgGraphRequest -ErrorAction SilentlyContinue
    if ($null -ne $mgCmd -and $null -ne $mgCmd.Parameters -and $mgCmd.Parameters.ContainsKey('SkipHttpErrorCheck')) {
        $supportsSkipHttpErrorCheck = $true
    }
    $delay = $InitialDelaySeconds
    for ($attempt = 1; ; $attempt++) {
        $request = @{ Method = $Method; Uri = $Uri; OutputType = 'HttpResponseMessage'; ErrorAction = 'Stop' }
        if ($supportsSkipHttpErrorCheck) { $request.SkipHttpErrorCheck = $true }
        if ($null -ne $Body) { $request.Body = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 15 }; if (-not $ContentType) { $ContentType = 'application/json' } }
        if ($InputFilePath) { $request.InputFilePath = $InputFilePath }
        if ($ContentType) { $request.ContentType = $ContentType }
        $response = $null
        try {
            $response = Invoke-MgGraphRequest @request
        } catch {
            $exResponse = $_.Exception.PSObject.Properties['Response']
            if (-not $supportsSkipHttpErrorCheck -and $null -ne $exResponse -and $null -ne $exResponse.Value) {
                $response = $exResponse.Value
            } else {
                throw
            }
        }
        $status = [int]$response.StatusCode
        if ($status -in 429, 500, 502, 503, 504 -and $attempt -lt $MaxAttempts) {
            $wait = $delay
            $retryProp = $response.Headers.PSObject.Properties['RetryAfter']
            $retryAfter = if ($null -ne $retryProp) { $retryProp.Value } else { $null }
            if ($null -ne $retryAfter -and $null -ne $retryAfter.Delta) { $wait = [int][Math]::Ceiling($retryAfter.Delta.TotalSeconds) }
            Write-Verbose "HTTP $status。$wait 秒待って再試行します（$attempt/$MaxAttempts）。"
            Start-Sleep -Seconds $wait
            $delay *= 2
            continue
        }
        $text = ''
        $contentTypeHeader = ''
        if ($null -ne $response.PSObject.Properties['Content'] -and $null -ne $response.Content) {
            $text = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            if ($response.Content.Headers -and $response.Content.Headers.ContentType) {
                $contentTypeHeader = "$($response.Content.Headers.ContentType)"
            }
        } elseif ($response -is [Net.WebResponse]) {
            $stream = $response.GetResponseStream()
            if ($null -ne $stream) {
                $streamReader = [IO.StreamReader]::new($stream, [Text.Encoding]::UTF8)
                try { $text = $streamReader.ReadToEnd() } finally { $streamReader.Dispose() }
            }
            $contentTypeHeader = [string]$response.ContentType
        }
        $json = $null
        if ($text -and $contentTypeHeader -match 'json') {
            $json = ConvertFrom-JsonToHashtable -Text $text
        }
        return [pscustomobject]@{ Status = $status; Json = $json; Text = $text.TrimStart([char]0xFEFF) }
    }
}

# ---- CSV の読み書き（テーブル = Headers と、文字列の配列の行） ----

function Read-CsvTable {
    <#
    .SYNOPSIS
    CSV（ファイルまたは文字列）を、ヘッダーと、文字列の配列の行（Rows）で返す。BOM の有無は問わない。
    すべての値を二重引用符で囲んだ形式（このリポジトリが書く形式）か、引用符のない形式は、文字列全体への置換と分割だけで高速に読む。
    それ以外（一部だけ引用符がある、値の中に引用符や改行がある、途中に空行がある）は、より遅い汎用のパーサーで読む。
    #>
    [CmdletBinding(DefaultParameterSetName = 'Path')]
    param([Parameter(Mandatory, ParameterSetName = 'Path')][string]$Path, [Parameter(Mandatory, ParameterSetName = 'Text')][string]$Text)
    if ($PSCmdlet.ParameterSetName -eq 'Path') { $Text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) }
    $Text = $Text.TrimStart([char]0xFEFF)
    $rowBreak = [char]2
    $cellBreak = [char]1
    $rowTexts = $null
    $delimiter = $cellBreak
    if ($Text.IndexOf([char]34) -lt 0) {
        $flat = $Text.TrimEnd("`r", "`n").Replace("`r`n", [string]$rowBreak).Replace("`n", [string]$rowBreak)
        if (-not $flat.Contains("$rowBreak$rowBreak")) { $rowTexts = $flat.Split($rowBreak); $delimiter = [char]',' }
    } else {
        # すべての値が二重引用符で囲まれ、値の中に引用符と改行がない形式かを、分割に使う置換の結果だけで判定する（正規表現での全文の走査を避ける）。
        $trimmed = $Text.TrimEnd("`r", "`n")
        if ($trimmed.Length -ge 2 -and $trimmed[0] -eq [char]34 -and $trimmed[$trimmed.Length - 1] -eq [char]34) {
            $flat = $trimmed.Substring(1, $trimmed.Length - 2).Replace("`"`r`n`"", [string]$rowBreak).Replace("`"`n`"", [string]$rowBreak).Replace('","', [string]$cellBreak)
            if ($flat.IndexOf([char]34) -lt 0 -and $flat.IndexOf([char]10) -lt 0 -and $flat.IndexOf([char]13) -lt 0) { $rowTexts = $flat.Split($rowBreak) }
        }
    }
    if ($null -ne $rowTexts -and $rowTexts.Length -gt 0 -and $rowTexts[0].Length -gt 0) {
        $rows = [string[][]]::new($rowTexts.Length - 1)
        for ($i = 1; $i -lt $rowTexts.Length; $i++) { $rows[$i - 1] = $rowTexts[$i].Split($delimiter) }
        return [pscustomobject]@{ Headers = [string[]]$rowTexts[0].Split($delimiter); Rows = $rows }
    }
    $reader = [IO.StringReader]::new($Text)
    $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
    $collected = [Collections.ArrayList]::new()
    $headers = $null
    try {
        $parser.SetDelimiters(',')
        $parser.HasFieldsEnclosedInQuotes = $true
        $parser.TrimWhiteSpace = $false
        $headers = $parser.ReadFields()
        while (-not $parser.EndOfData) { [void]$collected.Add($parser.ReadFields()) }
    } catch {
        if ($_.Exception -is [Microsoft.VisualBasic.FileIO.MalformedLineException] -or
            $_.Exception.InnerException -is [Microsoft.VisualBasic.FileIO.MalformedLineException]) {
            throw 'CSV の形式が正しくありません（データ内容は、エラーに含めません）。'
        }
        throw
    } finally { $parser.Dispose(); $reader.Dispose() }
    [pscustomobject]@{ Headers = [string[]]$headers; Rows = [string[][]]$collected.ToArray([string[]]) }
}

function Assert-TableHeaders {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Table, [Parameter(Mandatory)][string[]]$ExpectedHeaders)
    if ($null -eq $Table.Headers -or $Table.Headers.Length -ne $ExpectedHeaders.Count) { throw 'CSV の列数が、想定と一致しません。' }
    for ($i = 0; $i -lt $ExpectedHeaders.Count; $i++) {
        if ($Table.Headers[$i] -cne $ExpectedHeaders[$i]) { throw 'CSV の列名または列順が、想定と一致しません。' }
    }
    $width = $ExpectedHeaders.Count
    foreach ($row in $Table.Rows) { if ($row.Length -ne $width) { throw 'CSV に、列数の合わない行があります。' } }
}

function Read-ReportCsv {
    <#
    .SYNOPSIS
    列名と列順が想定どおりの CSV を、行ごとのオブジェクトで返す（小さなファイル用。大きなデータは Read-CsvTable を使う）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string[]]$ExpectedHeaders)
    $table = Read-CsvTable -Path $Path
    Assert-TableHeaders -Table $table -ExpectedHeaders $ExpectedHeaders
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($fields in $table.Rows) {
        $row = [ordered]@{}
        for ($i = 0; $i -lt $ExpectedHeaders.Count; $i++) { $row[$ExpectedHeaders[$i]] = $fields[$i] }
        $rows.Add([pscustomobject]$row)
    }
    $rows.ToArray()
}

function ConvertTo-ExportTable {
    <#
    .SYNOPSIS
    Graph または管理センターの CSV（テーブル）を、現行 CSV の 20 列・列順のテーブルに変換する。
    余分な列は無視する（管理センター側で列が増えても止まらない）。対応する列がなければ、値を作らずに停止する。
    Report Period は、28 と D28 のどちらも 28 にそろえる。28 日以外は停止する。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Table, [Parameter(Mandatory)][object[]]$Columns)
    $headers = @($Table.Headers | ForEach-Object { if ($null -eq $_) { '' } else { $_.Trim() } })
    $distinct = [Collections.Generic.HashSet[string]]::new([string[]]$headers, [StringComparer]::OrdinalIgnoreCase)
    if ($headers.Count -eq 0 -or $distinct.Count -ne $headers.Count) { throw 'CSV に、ヘッダーがないか、列名の重複があります。' }
    $sourceIndexes = [int[]]@(
        foreach ($column in $Columns) {
            $matched = -1
            foreach ($candidate in @($column.name) + @($column.candidates)) {
                for ($i = 0; $i -lt $headers.Count; $i++) { if ($headers[$i] -ieq $candidate) { $matched = $i; break } }
                if ($matched -ge 0) { break }
            }
            if ($matched -lt 0) { throw "現行 CSV の列「$($column.name)」に対応する列がありません。値は作りません。" }
            $matched
        }
    )
    $periodPosition = [Array]::IndexOf([string[]]@($Columns.name), 'Report Period')
    $width = $headers.Count
    $identity = ($width -eq $Columns.Count)
    $prefix = ($width -gt $Columns.Count)
    for ($i = 0; ($identity -or $prefix) -and $i -lt $sourceIndexes.Length; $i++) { if ($sourceIndexes[$i] -ne $i) { $identity = $false; $prefix = $false } }
    $columnCount = $Columns.Count
    $source = $Table.Rows
    $rows = [string[][]]::new($source.Count)
    for ($r = 0; $r -lt $rows.Length; $r++) {
        $fields = $source[$r]
        if ($fields.Length -ne $width) { throw 'CSV に、列数の合わない行があります。' }
        # 先頭から 20 列がそのまま対応するときは、行をコピーしない（余分な列は、後ろに残るだけで、列の位置は変わらない）。
        if ($identity -or $prefix) { $mapped = $fields }
        else { $mapped = [string[]]$fields[$sourceIndexes] }
        if ($mapped[$periodPosition] -cne '28') {
            $period = $mapped[$periodPosition].Trim()
            if ($period -ceq 'D28' -or $period -ceq 'd28' -or $period -ceq '28') { $mapped[$periodPosition] = '28' }
            else { throw '期間が 28 日以外のデータが含まれています。' }
        }
        $rows[$r] = $mapped
    }
    [pscustomobject]@{ Headers = [string[]]@($Columns.name); Rows = $rows }
}

function ConvertTo-ExportRows {
    <#
    .SYNOPSIS
    Graph の CSV（テキスト）を、現行 CSV の 20 列・列順の行（オブジェクト）に変換する。小さなデータ用。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$CsvText, [Parameter(Mandatory)][object[]]$Columns)
    $table = ConvertTo-ExportTable -Table (Read-CsvTable -Text $CsvText) -Columns $Columns
    $names = $table.Headers
    $result = [Collections.Generic.List[object]]::new()
    foreach ($fields in $table.Rows) {
        $row = [ordered]@{}
        for ($i = 0; $i -lt $names.Length; $i++) { $row[$names[$i]] = $fields[$i] }
        $result.Add([pscustomobject]$row)
    }
    $result.ToArray()
}

function Import-ReportSourceTable {
    <#
    .SYNOPSIS
    入力 CSV（Graph の取得結果、または管理センターの生ファイル）を読み、20 列・列順のテーブルにする。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][object[]]$Columns)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "入力ファイルがありません: $Path" }
    try { ConvertTo-ExportTable -Table (Read-CsvTable -Path $Path) -Columns $Columns }
    catch { throw ("入力 CSV を取り込めません: {0}" -f $_.Exception.Message) }
}

function Read-DepartmentMaster {
    <#
    .SYNOPSIS
    所属の一覧（UPN と部門の 2 列）を読む。列名は、UserPrincipalName と Department のほか、UPN、メールアドレス、部門、所属などの別名も使える。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $table = Read-CsvTable -Path $Path
    $headers = @($table.Headers | ForEach-Object { if ($null -eq $_) { '' } else { $_.Trim() } })
    $find = {
        param([string[]]$aliases)
        for ($i = 0; $i -lt $headers.Count; $i++) { foreach ($a in $aliases) { if ($headers[$i] -ieq $a) { return $i } } }
        -1
    }
    $upnIndex = & $find @('UserPrincipalName', 'User Principal Name', 'UPN', 'Email', 'Mail', 'メールアドレス', 'ユーザー プリンシパル名', 'ユーザープリンシパル名')
    $deptIndex = & $find @('Department', 'Dept', '部門', '所属', '部署', '部門名')
    if ($upnIndex -lt 0 -or $deptIndex -lt 0) {
        throw ("所属の一覧の列名が、想定と違います。『UserPrincipalName』と『Department』の 2 列にしてください（『UPN』『メールアドレス』『部門』『所属』なども使えます）。見つかった列: {0}" -f ($headers -join ', '))
    }
    $need = [Math]::Max($upnIndex, $deptIndex) + 1
    $source = $table.Rows
    $upns = [string[]]::new($source.Count)
    $departments = [string[]]::new($source.Count)
    for ($r = 0; $r -lt $upns.Length; $r++) {
        $fields = $source[$r]
        if ($fields.Length -lt $need) { throw '所属の一覧に、列数の足りない行があります。' }
        $upns[$r] = $fields[$upnIndex].Trim()
        $departments[$r] = $fields[$deptIndex].Trim()
    }
    [pscustomobject]@{ Upn = $upns; Department = $departments; Count = $upns.Length }
}

function ConvertTo-CsvLine {
    <#
    .SYNOPSIS
    値の配列を、すべて二重引用符で囲んだ CSV の 1 行にする（値の中の引用符は、二重にする）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyString()][string[]]$Cells)
    $separator = [string][char]1
    $joined = [string]::Join($separator, $Cells)
    if ($joined.Contains('"')) { $joined = $joined.Replace('"', '""') }
    '"' + $joined.Replace($separator, '","') + '"'
}

function New-CsvText {
    <#
    .SYNOPSIS
    ヘッダーと、CSV の行（文字列）から、CSV の本文を作る（CRLF）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string[]]$Headers, $Lines)
    $header = ConvertTo-CsvLine -Cells $Headers
    if ($null -eq $Lines -or $Lines.Count -eq 0) { return $header + "`r`n" }
    $array = if ($Lines -is [Collections.ArrayList]) { [string[]]$Lines.ToArray([string]) } else { [string[]]@($Lines) }
    $header + "`r`n" + [string]::Join("`r`n", $array) + "`r`n"
}

function ConvertTo-Utf8BomBytes {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    $encoding = [Text.UTF8Encoding]::new($true)
    $preamble = $encoding.GetPreamble()
    $body = $encoding.GetBytes($Text)
    $bytes = [byte[]]::new($preamble.Length + $body.Length)
    [Array]::Copy($preamble, 0, $bytes, 0, $preamble.Length)
    [Array]::Copy($body, 0, $bytes, $preamble.Length, $body.Length)
    , $bytes
}

function Get-CsvBytesFromTable {
    <#
    .SYNOPSIS
    ヘッダーと行（文字列の配列）から、BOM つき UTF-8 の CSV（すべての値を二重引用符で囲む、CRLF）を作る。行がなければ、ヘッダーだけ。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string[]]$Headers, $Rows)
    $lines = [Collections.ArrayList]::new()
    $width = $Headers.Count
    foreach ($row in $Rows) {
        $cells = if ($row.Length -gt $width) { [string[]]$row[0..($width - 1)] } else { $row }
        [void]$lines.Add((ConvertTo-CsvLine -Cells $cells))
    }
    ConvertTo-Utf8BomBytes -Text (New-CsvText -Headers $Headers -Lines $lines)
}

function Get-CsvBytes {
    [CmdletBinding()]
    param([object[]]$Rows, [Parameter(Mandatory)][string[]]$Headers)
    $table = [Collections.Generic.List[string[]]]::new()
    foreach ($object in $Rows) {
        $cells = [string[]]::new($Headers.Count)
        for ($i = 0; $i -lt $Headers.Count; $i++) { $cells[$i] = [string]$object.PSObject.Properties[$Headers[$i]].Value }
        $table.Add($cells)
    }
    Get-CsvBytesFromTable -Headers $Headers -Rows $table
}

function Get-AnonymousId {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Upn, [Parameter(Mandatory)][string]$Salt)
    $bytes = [Text.Encoding]::UTF8.GetBytes($Upn.Trim().ToLowerInvariant() + $Salt)
    (Get-Sha256Hex -Bytes $bytes).Substring(0, 12).ToLowerInvariant()
}

# ---- 部門別の振り分けと、公開前の検査 ----

function Get-DepartmentPlanTable {
    <#
    .SYNOPSIS
    所属の一覧と突合して、部門別の公開用の行と、隔離する行に振り分ける（テーブル版。5 万行でも数秒）。
    比較は、UPN と部門の大文字小文字を区別しない。部門名の表記は、所属の一覧で最初に出た表記を使う。
    隔離の理由: UPN の空欄、所属の一覧にない、部門の空欄、部門の食い違い、元データ内の UPN の重複。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Source, [Parameter(Mandatory)][AllowEmptyString()][string[]]$MasterUpn, [Parameter(Mandatory)][AllowEmptyString()][string[]]$MasterDepartment,
          [Parameter(Mandatory)][string[]]$PublicHeaders, [Parameter(Mandatory)][string]$Salt)
    $comparer = [StringComparer]::OrdinalIgnoreCase
    $headers = [string[]]$Source.Headers
    $upnIndex = [Array]::IndexOf($headers, 'User Principal Name')
    $nameIndex = [Array]::IndexOf($headers, 'Display Name')
    if ($upnIndex -lt 0 -or $nameIndex -lt 0) { throw '元データに、User Principal Name と Display Name の列がありません。' }
    $tail = $PublicHeaders.Count - 2
    if ($tail -lt 1 -or $PublicHeaders[$tail] -cne 'Department' -or $PublicHeaders[$tail + 1] -cne 'Anonymous ID') {
        throw '公開用の列は、末尾が Department と Anonymous ID である必要があります。'
    }
    $publicIndexes = [int[]]::new($tail)
    for ($i = 0; $i -lt $tail; $i++) {
        $publicIndexes[$i] = [Array]::IndexOf($headers, $PublicHeaders[$i])
        if ($publicIndexes[$i] -lt 0) { throw "元データに、公開用の列「$($PublicHeaders[$i])」がありません。" }
    }

    # ハッシュテーブルは、添字での参照が速い（ジェネリックの Dictionary や HashSet のメソッド呼び出しは、5 万行で数十秒かかる環境がある）。
    # MasterUpn と MasterDepartment は、前後の空白を除いた値を渡す（Read-DepartmentMaster が除く）。
    $canonical = [hashtable]::new($comparer)
    $firstOf = [hashtable]::new($comparer)
    $bad = [hashtable]::new($comparer)
    for ($i = 0; $i -lt $MasterUpn.Length; $i++) {
        $key = $MasterUpn[$i]
        if ($key.Length -eq 0) { continue }
        $department = $MasterDepartment[$i]
        $shown = ''
        if ($department.Length -gt 0) {
            $shown = $canonical[$department]
            if ($null -eq $shown) { $canonical[$department] = $department; $shown = $department }
        }
        $first = $firstOf[$key]
        if ($null -ne $first) {
            $f = 0
            if ($shown.Length -eq 0) { $f = 1 }
            if ($shown -ine $first) { $f = $f -bor 2 }
            if ($f -ne 0) { $old = $bad[$key]; $bad[$key] = $(if ($null -eq $old) { $f } else { $old -bor $f }) }
        } else {
            $firstOf[$key] = $shown
            if ($shown.Length -eq 0) { $bad[$key] = 1 }
        }
    }

    # 元データの UPN と表示名は、列ごとにまとめて取り出し、前後の空白の除去、小文字化、集合化は、文字列全体への処理で行う。
    $rows = $Source.Rows
    $count = $rows.Count
    $upnColumn = [string[]]::new($count)
    $nameColumn = [string[]]::new($count)
    for ($r = 0; $r -lt $count; $r++) { $row = $rows[$r]; $upnColumn[$r] = $row[$upnIndex]; $nameColumn[$r] = $row[$nameIndex] }
    $separator = [string][char]1
    $trimPattern = '(?<=\A|\x01)\s+|\s+(?=\x01|\z)'
    $keyText = [regex]::Replace([string]::Join($separator, $upnColumn), $trimPattern, '')
    $keys = $keyText.Split([char]1)
    $lowerKeys = $keyText.ToLowerInvariant().Split([char]1)
    $trimmedNames = [regex]::Replace([string]::Join($separator, $nameColumn), $trimPattern, '').Split([char]1)
    $identifiers = [Collections.Generic.HashSet[string]]::new($keys, $comparer)
    $identifiers.UnionWith($upnColumn)
    $identifiers.UnionWith($nameColumn)
    $identifiers.UnionWith($trimmedNames)
    [void]$identifiers.Remove('')
    $duplicates = [hashtable]::new($comparer)
    $hasDuplicates = $false
    if ([Collections.Generic.HashSet[string]]::new($keys, $comparer).Count -lt $count) {
        $hasDuplicates = $true
        $seenKeys = [hashtable]::new($comparer)
        for ($r = 0; $r -lt $count; $r++) { $key = $keys[$r]; if ($seenKeys[$key]) { $duplicates[$key] = 1 } else { $seenKeys[$key] = 1 } }
    }

    # 公開用の行は、部門別の CSV の 1 行（文字列）として、その場で作る。公開用の列は、先頭と、4 列目以降（表示名と UPN を除く）を想定する。
    $contiguous = ($publicIndexes.Length -ge 2 -and $publicIndexes[0] -eq 0)
    for ($i = 1; $contiguous -and $i -lt $publicIndexes.Length; $i++) { if ($publicIndexes[$i] -ne $i + 2) { $contiguous = $false } }
    $departments = [hashtable]::new($comparer)
    $quarantine = [Collections.ArrayList]::new()
    $idSeen = [hashtable]::new()
    $utf8 = [Text.Encoding]::UTF8
    $mid = $publicIndexes.Length - 1
    $sourceWidth = $headers.Length
    $hasBad = $bad.Count -gt 0
    # 匿名 ID の入力（小文字の UPN + 塩）が、すべて ASCII なら、1 つのバッファにまとめて、位置と長さでハッシュする（行ごとの変換を省く）。
    $hexByte = [string[]]::new(256)
    for ($b = 0; $b -lt 256; $b++) { $hexByte[$b] = $b.ToString('x2') }
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $saltLength = $Salt.Length
        $hashText = [string]::Join($Salt, $lowerKeys) + $Salt
        $bulk = ($utf8.GetByteCount($hashText) -eq $hashText.Length)
        [byte[]]$hashBuffer = $null
        if ($bulk) { $hashBuffer = $utf8.GetBytes($hashText) }
        $hashPosition = 0
        for ($r = 0; $r -lt $count; $r++) {
            $row = $rows[$r]
            $key = $keys[$r]
            $hashStart = $hashPosition
            $hashPosition += $lowerKeys[$r].Length + $saltLength
            $reason = ''
            $department = ''
            if ($key.Length -eq 0) { $reason = 'EmptyUPN' }
            else {
                $shown = $firstOf[$key]
                if ($null -eq $shown) { $reason = 'UnmatchedUPN' }
                else {
                    $f = $(if ($hasBad) { $bad[$key] } else { $null })
                    if ($null -ne $f) {
                        if ($f -band 1) { $reason = 'EmptyDepartment' }
                        if ($f -band 2) { $reason = $(if ($reason) { "$reason;ConflictingDepartments" } else { 'ConflictingDepartments' }) }
                    } else { $department = $shown }
                }
            }
            if ($hasDuplicates -and $duplicates[$key]) { $reason = $(if ($reason) { "$reason;DuplicateSourceUPN" } else { 'DuplicateSourceUPN' }) }
            if ($reason) {
                $cells = if ($row.Length -gt $sourceWidth) { [string[]]$row[0..($sourceWidth - 1)] } else { $row }
                [void]$quarantine.Add((ConvertTo-CsvLine -Cells ([string[]]($cells + $reason))))
                continue
            }
            $digest = $(if ($bulk) { $sha.ComputeHash($hashBuffer, $hashStart, $lowerKeys[$r].Length + $saltLength) } else { $sha.ComputeHash($utf8.GetBytes($lowerKeys[$r] + $Salt)) })
            $id = $hexByte[$digest[0]] + $hexByte[$digest[1]] + $hexByte[$digest[2]] + $hexByte[$digest[3]] + $hexByte[$digest[4]] + $hexByte[$digest[5]]
            if ($idSeen[$id]) { throw '匿名 ID が衝突しました。公開を停止します。' }
            $idSeen[$id] = 1
            $escapedDept = if ($department.Contains('"')) { $department.Replace('"', '""') } else { $department }
            $line = if ($contiguous) {
                '"' + $row[0] + '","' + [string]::Join('","', $row, 3, $mid) + '","' + $escapedDept + '","' + $id + '"'
            } else {
                ConvertTo-CsvLine -Cells ([string[]]($row[$publicIndexes] + $department + $id))
            }
            $list = $departments[$department]
            if ($null -eq $list) { $list = [Collections.ArrayList]::new(); $departments[$department] = $list }
            [void]$list.Add($line)
        }
    } finally {
        $sha.Dispose()
    }
    [pscustomobject]@{
        Departments = $departments; Quarantine = $quarantine; Identifiers = $identifiers
        SourceHeaders = $headers; PublicHeaders = $PublicHeaders
    }
}

function Get-DepartmentPlan {
    <#
    .SYNOPSIS
    Get-DepartmentPlanTable の、オブジェクト版（小さなデータ、テスト用）。
    #>
    [CmdletBinding()]
    param([object[]]$Source, [object[]]$Master, [string[]]$PublicHeaders, [string]$Salt)
    if ($Source.Count -eq 0) {
        return [pscustomobject]@{ Departments = @{}; Quarantine = [Collections.Generic.List[object]]::new(); Identifiers = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase) }
    }
    $headers = [string[]]@($Source[0].PSObject.Properties.Name)
    $rows = [Collections.Generic.List[string[]]]::new()
    foreach ($object in $Source) { $rows.Add([string[]]@($object.PSObject.Properties | ForEach-Object { [string]$_.Value })) }
    $masterUpn = [string[]]@($Master | ForEach-Object { ([string]$_.UserPrincipalName).Trim() })
    $masterDepartment = [string[]]@($Master | ForEach-Object { ([string]$_.Department).Trim() })
    $plan = Get-DepartmentPlanTable -Source ([pscustomobject]@{ Headers = $headers; Rows = $rows }) -MasterUpn $masterUpn -MasterDepartment $masterDepartment -PublicHeaders $PublicHeaders -Salt $Salt
    $departments = @{}
    foreach ($name in $plan.Departments.Keys) {
        $list = [Collections.Generic.List[object]]::new()
        foreach ($cells in (Read-CsvTable -Text (New-CsvText -Headers $PublicHeaders -Lines $plan.Departments[$name])).Rows) {
            $row = [ordered]@{}
            for ($i = 0; $i -lt $PublicHeaders.Count; $i++) { $row[$PublicHeaders[$i]] = $cells[$i] }
            $list.Add([pscustomobject]$row)
        }
        $departments[$name] = $list
    }
    $quarantine = [Collections.Generic.List[object]]::new()
    $quarantineHeaders = $headers + @('QuarantineReason')
    foreach ($cells in (Read-CsvTable -Text (New-CsvText -Headers $quarantineHeaders -Lines $plan.Quarantine)).Rows) {
        $row = [ordered]@{}
        for ($i = 0; $i -lt $quarantineHeaders.Length; $i++) { $row[$quarantineHeaders[$i]] = $cells[$i] }
        $quarantine.Add([pscustomobject]$row)
    }
    [pscustomobject]@{ Departments = $departments; Quarantine = $quarantine; Identifiers = $plan.Identifiers }
}

function Assert-PublicCsvText {
    <#
    .SYNOPSIS
    公開前の検査（CSV の本文）。1 件でも不合格なら停止する。行数に比例した時間で終わる（文字列全体への処理だけで、セルごとの繰り返しはしない）。
    (a) ヘッダーが、許可リストと列名・列順まで一致する。(b) どのセルにも @ がない。
    (c) 数値の列は非負整数か空、日付の列は空か日付形式、Anonymous ID は 12 桁の 16 進数、Department は有効な部門（指定時）。値は、すべて二重引用符で囲まれている。
    (d) 元の表示名と UPN に、どのセルも完全一致しない（正当な部門名と、数字だけの値は除く）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [Parameter(Mandatory)][string[]]$Headers, [int]$ExpectedRows = -1, $Identifiers, $ValidDepartments)
    $comparer = [StringComparer]::OrdinalIgnoreCase
    $Text = $Text.TrimStart([char]0xFEFF)
    $newline = $Text.IndexOf("`n")
    $headerLine = if ($newline -lt 0) { $Text.TrimEnd("`r") } else { $Text.Substring(0, $newline).TrimEnd("`r") }
    $body = if ($newline -lt 0) { '' } else { $Text.Substring($newline + 1) }
    if ($headerLine -cne (ConvertTo-CsvLine -Cells $Headers)) { throw '公開前の検査: 列が許可リストと異なります。' }
    if ([Array]::IndexOf($Headers, 'Department') -lt 0 -or [Array]::IndexOf($Headers, 'Anonymous ID') -lt 0) { throw '公開前の検査: Department と Anonymous ID の列がありません。' }
    if ($body.Contains('@')) { throw '公開前の検査: セルに @ が含まれています。' }

    $numeric = @('Report Period', 'Prompts submitted for All Apps', 'Prompts submitted for Copilot Chat (work)', 'Prompts submitted for Copilot Chat (web)', 'Active Usage Days for All Apps')
    $date = '(?:(?:\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?Z?)?)?'
    $department = '(?:[^"\r\n]|"")+'
    if ($null -ne $ValidDepartments) {
        $names = @($ValidDepartments | ForEach-Object { [regex]::Escape($_.Replace('"', '""')) })
        $department = if ($names.Count -gt 0) { '(?i:' + ($names -join '|') + ')' } else { '(?!)' }
    }
    $patterns = foreach ($header in $Headers) {
        if ($header -ceq 'Department') { $department }
        elseif ($header -ceq 'Anonymous ID') { '[0-9a-f]{12}' }
        elseif ($header -cin $numeric) { '\d*' }
        elseif ($header -cmatch '^(Report Refresh Date|Last Activity Date|Last activity date of .+)$') { $date }
        else { throw '公開前の検査: 許可リストにない列があります。' }
    }
    $options = [Text.RegularExpressions.RegexOptions]::Multiline -bor [Text.RegularExpressions.RegexOptions]::CultureInvariant
    $rowPattern = [regex]::new('^"' + ($patterns -join '","') + '"\r?$', $options)
    $rest = $rowPattern.Replace($body, '')
    if ($rest.Replace("`r", '').Replace("`n", '').Length -ne 0) { throw '公開前の検査: セルの形式（数値、日付、匿名 ID、値の囲み）が想定と異なります。' }

    $count = $body.Length - $body.Replace("`n", '').Length
    if ($body.Length -gt 0 -and -not $body.EndsWith("`n")) { $count++ }
    if ($ExpectedRows -ge 0 -and $count -ne $ExpectedRows) { throw '公開前の検査: 行数が、想定と一致しません。' }

    if ($null -ne $Identifiers -and $body.Length -gt 0) {
        $separator = [string][char]1
        $flat = $body.Replace("`"`r`n`"", $separator).Replace("`"`n`"", $separator).Replace('","', $separator)
        if ($flat.StartsWith('"')) { $flat = $flat.Substring(1) }
        if ($flat.EndsWith("`"`r`n")) { $flat = $flat.Substring(0, $flat.Length - 3) }
        elseif ($flat.EndsWith("`"`n")) { $flat = $flat.Substring(0, $flat.Length - 2) }
        elseif ($flat.EndsWith('"')) { $flat = $flat.Substring(0, $flat.Length - 1) }
        $flat = $flat.Replace('""', '"')
        $hits = [Collections.Generic.HashSet[string]]::new([string[]]$flat.Split([char]1), $comparer)
        if ($Identifiers -isnot [Collections.Generic.HashSet[string]]) { $Identifiers = [Collections.Generic.HashSet[string]]::new([string[]]@($Identifiers), $comparer) }
        $hits.IntersectWith($Identifiers)
        if ($null -ne $ValidDepartments) { $hits.ExceptWith($ValidDepartments) }
        foreach ($hit in $hits) {
            if ($hit -ne '' -and $hit -notmatch '^\d+$') { throw '公開前の検査: セルに、元の表示名または UPN が残っています。' }
        }
    }
}

function ConvertTo-SafeDepartmentFolderName {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Department)
    $safe = [regex]::Replace($Department, '[<>:"/\\|?*\x00-\x1f]', '_').Trim().TrimEnd('.', ' ')
    if ([string]::IsNullOrWhiteSpace($safe)) { $safe = 'Department' }
    if ($safe -match '^(?i:con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)') { $safe = '_' + $safe }
    if ($safe.Length -gt 100) { $safe = $safe.Substring(0, 100).TrimEnd('.', ' ') }
    return $safe
}

function Get-DepartmentFolderMap {
    <#
    .SYNOPSIS
    部門名の一覧から、OS と SharePoint で安全なフォルダー名への対応表を返す。
    通常の部門名はそのまま使い、/ や : を含む部門名は _ に置き換え、万一別部門同士が衝突した場合だけ短いハッシュを付ける。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string[]]$Departments)
    $folderByDept = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    $usedFolders = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($dept in ($Departments | Sort-Object)) {
        $candidate = ConvertTo-SafeDepartmentFolderName -Department $dept
        if ($usedFolders.ContainsKey($candidate) -and ($usedFolders[$candidate] -ine $dept)) {
            $suffix = (Get-Sha256Hex -Bytes ([Text.Encoding]::UTF8.GetBytes($dept.ToLowerInvariant()))).Substring(0, 6).ToLowerInvariant()
            $candidate = "${candidate}_$suffix"
        }
        $usedFolders[$candidate] = $dept
        $folderByDept[$dept] = $candidate
    }
    return $folderByDept
}

function Assert-PublicTable {
    <#
    .SYNOPSIS
    Assert-PublicCsvText の、テーブル版（Headers と、文字列の配列の行）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Table, [Parameter(Mandatory)][string[]]$Headers, $Identifiers, $ValidDepartments)
    if ($null -eq $Table.Headers -or $Table.Headers.Length -ne $Headers.Count) { throw '公開前の検査: 列数が想定と異なります。' }
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        if ($Table.Headers[$i] -cne $Headers[$i]) { throw '公開前の検査: 列が許可リストと異なります。' }
    }
    $lines = [Collections.ArrayList]::new()
    foreach ($row in $Table.Rows) {
        if ($row.Length -ne $Headers.Count) { throw '公開前の検査: 列数が想定と異なります。' }
        [void]$lines.Add((ConvertTo-CsvLine -Cells $row))
    }
    Assert-PublicCsvText -Text (New-CsvText -Headers $Headers -Lines $lines) -Headers $Headers -ExpectedRows $lines.Count -Identifiers $Identifiers -ValidDepartments $ValidDepartments
}

function Assert-PublicReport {
    <#
    .SYNOPSIS
    Assert-PublicTable の、オブジェクト版（小さなデータ、テスト用）。ValidDepartments を渡すと、Department の値も検査する。
    #>
    [CmdletBinding()]
    param([object[]]$Rows, [string[]]$Headers, $Identifiers, [string]$CsvText, $ValidDepartments)
    $table = [Collections.Generic.List[string[]]]::new()
    foreach ($row in $Rows) {
        $properties = @($row.PSObject.Properties)
        if ($properties.Count -ne $Headers.Count) { throw '公開前の検査: 列数が想定と異なります。' }
        for ($i = 0; $i -lt $Headers.Count; $i++) {
            if ($properties[$i].Name -cne $Headers[$i]) { throw '公開前の検査: 列が許可リストと異なります。' }
        }
        $table.Add([string[]]@($properties | ForEach-Object { [string]$_.Value }))
    }
    if ($CsvText -and $CsvText.Contains('@')) { throw '公開前の検査: CSV の文字列に @ が含まれています。' }
    Assert-PublicTable -Table ([pscustomobject]@{ Headers = $Headers; Rows = $table }) -Headers $Headers -Identifiers $Identifiers -ValidDepartments $ValidDepartments
}

function Test-WrittenCsv {
    <#
    .SYNOPSIS
    書いたファイルを読み戻して確認する。Identifiers を渡すと、公開前の検査（Assert-PublicCsvText）まで行う。
    渡さない（隔離 CSV、または検査済みの本文のコピー）ときは、ヘッダー、行数と、ExpectedHash があれば内容のハッシュを確認する。
    ContentAlreadyAsserted は、ExpectedHash が、検査に通したバイト列のハッシュで、読み戻した内容と一致したときに限り、同じ内容の再検査を省く（ヘッダーと行数は、確認する）。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string[]]$Headers, [Parameter(Mandatory)][int]$ExpectedRows, $Identifiers, $ValidDepartments, [string]$ExpectedHash, [switch]$ContentAlreadyAsserted)
    if ($ExpectedHash -and (Get-FileSha256Hex -LiteralPath $Path) -cne $ExpectedHash) { throw '書いた内容が、想定の CSV と一致しません。' }
    $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF)
    if ($null -ne $Identifiers -and -not ($ContentAlreadyAsserted -and $ExpectedHash)) {
        Assert-PublicCsvText -Text $text -Headers $Headers -ExpectedRows $ExpectedRows -Identifiers $Identifiers -ValidDepartments $ValidDepartments
        return
    }
    $newline = $text.IndexOf("`n")
    $headerLine = if ($newline -lt 0) { $text.TrimEnd("`r") } else { $text.Substring(0, $newline).TrimEnd("`r") }
    if ($headerLine -cne (ConvertTo-CsvLine -Cells $Headers)) { throw 'CSV の列名または列順が、想定と一致しません。' }
    $body = if ($newline -lt 0) { '' } else { $text.Substring($newline + 1) }
    $count = $body.Length - $body.Replace("`n", '').Length
    if ($body.Length -gt 0 -and -not $body.EndsWith("`n")) { $count++ }
    if ($count -ne $ExpectedRows) { throw '保存した CSV の行数が、想定と一致しません。' }
}

function Write-VerifiedCsv {
    <#
    .SYNOPSIS
    一時ファイルへ書き、読み戻して列順と行数（と、指定があれば公開前の検査）を確認してから、確定する。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][string[]]$Headers,
          [Parameter(Mandatory)][int]$ExpectedRows, $Identifiers, $ValidDepartments, [switch]$Overwrite)
    $temporary = Join-Path (Split-Path -Parent $Path) ('.write-' + [guid]::NewGuid().ToString('N') + '.tmp')
    $expectedHash = Get-Sha256Hex -Bytes $Bytes
    try {
        [IO.File]::WriteAllBytes($temporary, $Bytes)
        Test-WrittenCsv -Path $temporary -Headers $Headers -ExpectedRows $ExpectedRows -Identifiers $Identifiers -ValidDepartments $ValidDepartments -ExpectedHash $expectedHash
        Move-VerifiedFile -Source $temporary -Destination $Path -Overwrite:$Overwrite
    } finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary }
    }
}

function Publish-LocalReportFile {
    <#
    .SYNOPSIS
    公開用 CSV を、PC の同期フォルダー（OneDrive、SharePoint など）の部門フォルダーに、固定のファイル名で配置する。Graph には接続しない。
    同じフォルダーの一時ファイルに書き、読み戻して検査（と SHA-256 の一致）をしてから上書きし、確定したファイルも読み戻して確認する。再実行しても、ファイルは増えない。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Directory, [Parameter(Mandatory)][string]$Department, [Parameter(Mandatory)][string]$FileName,
          [Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][string[]]$Headers, [Parameter(Mandatory)][int]$ExpectedRows,
          $Identifiers, $ValidDepartments, [switch]$ContentAlreadyAsserted)
    $folder = Join-Path $Directory $Department
    if (-not (Test-Path -LiteralPath $folder)) { [void](New-Item -ItemType Directory -Path $folder) }
    $target = Join-Path $folder $FileName
    $expectedHash = Get-Sha256Hex -Bytes $Bytes
    $replaced = Test-Path -LiteralPath $target -PathType Leaf
    $temporary = Join-Path $folder ('.write-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllBytes($temporary, $Bytes)
        Test-WrittenCsv -Path $temporary -Headers $Headers -ExpectedRows $ExpectedRows -Identifiers $Identifiers -ValidDepartments $ValidDepartments -ExpectedHash $expectedHash -ContentAlreadyAsserted:$ContentAlreadyAsserted
        Move-VerifiedFile -Source $temporary -Destination $target -Overwrite
    } finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary }
    }
    if ((Get-FileSha256Hex -LiteralPath $target) -cne $expectedHash) { throw '配置した内容が、検査済みの CSV と一致しません。' }
    $files = @(Get-ChildItem -LiteralPath $folder -File -Filter $FileName)
    if ($files.Count -ne 1) { throw '配置後の確認に失敗しました（ファイルが 1 件ではありません）。' }
    [pscustomobject]@{ Department = $Department; Rows = $ExpectedRows; Status = 'Verified'; Replaced = $replaced; Hash = $expectedHash }
}

# ---- 集計 ----

function New-DepartmentStat {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Department, [Parameter(Mandatory)][int]$Users, [Parameter(Mandatory)][int]$ActiveUsers,
          [Parameter(Mandatory)][long]$Prompts, [Parameter(Mandatory)][long]$Days)
    [pscustomobject]@{
        Department = $Department
        Users = $Users
        ActiveUsers = $ActiveUsers
        TotalPrompts = $Prompts
        PromptsPerUser = [Math]::Round($Prompts / [Math]::Max(1, $Users), 2)
        ActiveDaysPerUser = [Math]::Round($Days / [Math]::Max(1, $Users), 2)
    }
}

function Get-DepartmentStats {
    <#
    .SYNOPSIS
    部門別の公開用 CSV の行から、部門ごとの集計（利用者数、利用のあった人数、プロンプト数、平均）を作る。個人の情報は含まない。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$RowsByDepartment)
    foreach ($department in ($RowsByDepartment.Keys | Sort-Object)) {
        $rows = @($RowsByDepartment[$department])
        $prompts = 0; $days = 0; $active = 0
        foreach ($row in $rows) {
            $p = 0; $d = 0
            [void][int]::TryParse([string]$row.'Prompts submitted for All Apps', [ref]$p)
            [void][int]::TryParse([string]$row.'Active Usage Days for All Apps', [ref]$d)
            $prompts += $p; $days += $d
            if ($p -gt 0 -or -not [string]::IsNullOrWhiteSpace([string]$row.'Last Activity Date')) { $active++ }
        }
        New-DepartmentStat -Department $department -Users $rows.Count -ActiveUsers $active -Prompts $prompts -Days $days
    }
}

function Get-DepartmentRanking {
    <#
    .SYNOPSIS
    プロンプト数の多い部門の上位を返す。利用者が MinUsers 人に満たない部門は、個人が推測されうるため、順位から除く。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object[]]$Stats, [int]$MinUsers = 3, [int]$Top = 3)
    @($Stats | Where-Object { $_.Users -ge $MinUsers } | Sort-Object @{ Expression = 'TotalPrompts'; Descending = $true }, Department | Select-Object -First $Top)
}

function Get-DepartmentSurge {
    <#
    .SYNOPSIS
    前回の集計と比べて、プロンプト数が伸びた部門の上位を返す。前回が MinPreviousPrompts 未満の部門と、少数部門は除く。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object[]]$Current, [Parameter(Mandatory)][object[]]$Previous,
          [int]$MinUsers = 3, [int]$MinPreviousPrompts = 10, [int]$Top = 3)
    $previousByName = @{}
    foreach ($entry in $Previous) { $previousByName[$entry.Department] = $entry }
    $result = foreach ($entry in $Current) {
        if ($entry.Users -lt $MinUsers -or -not $previousByName.ContainsKey($entry.Department)) { continue }
        $before = $previousByName[$entry.Department].TotalPrompts
        if ($before -lt $MinPreviousPrompts) { continue }
        $growth = [Math]::Round(($entry.TotalPrompts - $before) / $before, 4)
        if ($growth -le 0) { continue }
        [pscustomobject]@{ Department = $entry.Department; Previous = $before; Current = $entry.TotalPrompts; GrowthRate = $growth }
    }
    @($result | Sort-Object @{ Expression = 'GrowthRate'; Descending = $true }, Department | Select-Object -First $Top)
}

Export-ModuleMember -Function *
