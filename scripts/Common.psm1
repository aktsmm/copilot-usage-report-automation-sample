#Requires -Version 7.2
# 共通関数。設定の読み込み、Graph への接続と呼び出し（再試行つき）、CSV の読み書きと検査、部門別の振り分け、集計。
# トークンの値は、この中で取得も保存もしない（Microsoft Graph PowerShell SDK が管理する）。
Set-StrictMode -Version Latest
Add-Type -AssemblyName Microsoft.VisualBasic

$script:GraphHost = 'graph.microsoft.com'

function Get-RepoRoot { Split-Path -Parent $PSScriptRoot }

function Resolve-RepoPath {
    param([Parameter(Mandatory)][string]$Path)
    if ([IO.Path]::IsPathRooted($Path)) { return $Path }
    [IO.Path]::GetFullPath((Join-Path (Get-RepoRoot) $Path))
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
    $tenantId = [string](& $get 'tenantId' '')
    if ($tenantId -eq '00000000-0000-0000-0000-000000000000') { $tenantId = '' }
    $minUsers = [int](& $get 'minUsers' 3)
    if ($minUsers -lt 1) { throw 'minUsers は 1 以上にしてください。' }
    [pscustomobject]@{
        TenantId     = $tenantId
        SiteUrl      = [string](& $get 'siteUrl' '')
        UploadScopes = @(& $get 'uploadScopes' @('Sites.Selected'))
        DataDirectory = Resolve-RepoPath ([string](& $get 'dataDirectory' './output'))
        MasterPath   = Resolve-RepoPath ([string](& $get 'masterPath' './data/dept-master.csv'))
        MinUsers     = $minUsers
    }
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

function Connect-ReportGraph {
    <#
    .SYNOPSIS
    実行者本人のブラウザーサインインで Microsoft Graph に接続し、必要なスコープが付いていることを確認する。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)][string[]]$Scopes)
    if (-not (Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) {
        throw 'Microsoft Graph PowerShell SDK がありません。Install-Module Microsoft.Graph.Authentication -Scope CurrentUser を実行してください。'
    }
    $connect = @{ Scopes = $Scopes; NoWelcome = $true; ErrorAction = 'Stop' }
    if ($Config.TenantId) { $connect.TenantId = $Config.TenantId }
    try { Connect-MgGraph @connect | Out-Null }
    catch {
        throw ("サインインに失敗しました: {0} 「管理者の承認が必要」の画面で止まった場合は、アプリへの管理者の同意がありません（docs/permissions.md の「管理者が同意する方法」を参照）。" -f $_.Exception.Message)
    }
    $context = Get-MgContext
    if ($Config.TenantId -and $context.TenantId -ne $Config.TenantId) {
        throw '接続したテナントが、config.json の tenantId と一致しません。'
    }
    $missing = @($Scopes | Where-Object { $_ -notin @($context.Scopes) })
    if ($missing.Count -gt 0) {
        throw ("必要なスコープが付いていません: {0}。管理者の同意が必要な可能性があります（手順書の「管理者が同意する」を参照）。" -f ($missing -join ', '))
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
    $delay = $InitialDelaySeconds
    for ($attempt = 1; ; $attempt++) {
        $request = @{ Method = $Method; Uri = $Uri; OutputType = 'HttpResponseMessage'; SkipHttpErrorCheck = $true; ErrorAction = 'Stop' }
        if ($null -ne $Body) { $request.Body = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 15 }; if (-not $ContentType) { $ContentType = 'application/json' } }
        if ($InputFilePath) { $request.InputFilePath = $InputFilePath }
        if ($ContentType) { $request.ContentType = $ContentType }
        $response = Invoke-MgGraphRequest @request
        $status = [int]$response.StatusCode
        if ($status -in 429, 500, 502, 503, 504 -and $attempt -lt $MaxAttempts) {
            $wait = $delay
            $retryAfter = $response.Headers.RetryAfter
            if ($null -ne $retryAfter -and $null -ne $retryAfter.Delta) { $wait = [int][Math]::Ceiling($retryAfter.Delta.TotalSeconds) }
            Write-Verbose "HTTP $status。$wait 秒待って再試行します（$attempt/$MaxAttempts）。"
            Start-Sleep -Seconds $wait
            $delay *= 2
            continue
        }
        $text = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        $json = $null
        if ($text -and $response.Content.Headers.ContentType -and "$($response.Content.Headers.ContentType)" -match 'json') {
            $json = $text | ConvertFrom-Json -AsHashtable -Depth 30
        }
        return [pscustomobject]@{ Status = $status; Json = $json; Text = $text.TrimStart([char]0xFEFF) }
    }
}

function Read-ReportCsv {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string[]]$ExpectedHeaders)
    $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($Path, [Text.Encoding]::UTF8)
    $rows = [Collections.Generic.List[object]]::new()
    try {
        $parser.SetDelimiters(',')
        $parser.HasFieldsEnclosedInQuotes = $true
        $parser.TrimWhiteSpace = $false
        $headers = $parser.ReadFields()
        if ($null -eq $headers -or $headers.Count -ne $ExpectedHeaders.Count) { throw 'CSV の列数が、想定と一致しません。' }
        for ($i = 0; $i -lt $headers.Count; $i++) {
            if ($headers[$i] -cne $ExpectedHeaders[$i]) { throw 'CSV の列名または列順が、想定と一致しません。' }
        }
        while (-not $parser.EndOfData) {
            $fields = $parser.ReadFields()
            if ($fields.Count -ne $headers.Count) { throw 'CSV に、列数の合わない行があります。' }
            $row = [ordered]@{}
            for ($i = 0; $i -lt $headers.Count; $i++) { $row[$headers[$i]] = $fields[$i] }
            $rows.Add([pscustomobject]$row)
        }
    } catch {
        if ($_.Exception -is [Microsoft.VisualBasic.FileIO.MalformedLineException] -or
            $_.Exception.InnerException -is [Microsoft.VisualBasic.FileIO.MalformedLineException]) {
            throw 'CSV の形式が正しくありません（データ内容は、エラーに含めません）。'
        }
        throw
    } finally { $parser.Dispose() }
    $rows.ToArray()
}

function ConvertTo-ExportRows {
    <#
    .SYNOPSIS
    Graph の CSV（テキスト）を、現行 CSV の 20 列・列順の行に変換する。対応する列がなければ、値を作らずに停止する。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$CsvText, [Parameter(Mandatory)][object[]]$Columns)
    $reader = [IO.StringReader]::new($CsvText.TrimStart([char]0xFEFF))
    $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
    $rows = [Collections.Generic.List[object]]::new()
    try {
        $parser.SetDelimiters(',')
        $parser.HasFieldsEnclosedInQuotes = $true
        $parser.TrimWhiteSpace = $false
        $headers = $parser.ReadFields()
        if ($null -eq $headers -or @($headers | Select-Object -Unique).Count -ne $headers.Count) {
            throw 'Graph の CSV に、ヘッダーがないか、列名の重複があります。'
        }
        $sourceIndexes = @(
            foreach ($column in $Columns) {
                $matched = -1
                foreach ($candidate in $column.candidates) {
                    for ($i = 0; $i -lt $headers.Count; $i++) { if ($headers[$i] -ieq $candidate) { $matched = $i; break } }
                    if ($matched -ge 0) { break }
                }
                if ($matched -lt 0) { throw "現行 CSV の列「$($column.name)」に対応する Graph の列がありません。値は作りません。" }
                $matched
            }
        )
        while (-not $parser.EndOfData) {
            $fields = $parser.ReadFields()
            if ($fields.Count -ne $headers.Count) { throw 'Graph の CSV に、列数の合わない行があります。' }
            $row = [ordered]@{}
            for ($i = 0; $i -lt $Columns.Count; $i++) { $row[$Columns[$i].name] = $fields[$sourceIndexes[$i]] }
            if ($row['Report Period'] -ne '28') { throw '期間が 28 日以外のデータが含まれています。' }
            $rows.Add([pscustomobject]$row)
        }
    } catch {
        if ($_.Exception -is [Microsoft.VisualBasic.FileIO.MalformedLineException] -or
            $_.Exception.InnerException -is [Microsoft.VisualBasic.FileIO.MalformedLineException]) {
            throw 'Graph の CSV の形式が正しくありません。'
        }
        throw
    } finally { $parser.Dispose(); $reader.Dispose() }
    $rows.ToArray()
}

function Get-AnonymousId {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Upn, [Parameter(Mandatory)][string]$Salt)
    $bytes = [Text.Encoding]::UTF8.GetBytes($Upn.Trim().ToLowerInvariant() + $Salt)
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)).Substring(0, 12).ToLowerInvariant()
}

function Get-DepartmentPlan {
    <#
    .SYNOPSIS
    所属の一覧（UPN と部門）と突合して、部門別の公開用の行と、隔離する行に振り分ける。
    隔離の理由: UPN の空欄、所属の一覧にない、部門の空欄、部門の食い違い、元データ内の UPN の重複。
    #>
    [CmdletBinding()]
    param([object[]]$Source, [object[]]$Master, [string[]]$PublicHeaders, [string]$Salt)
    $lookup = @{}
    foreach ($entry in $Master) {
        $key = $entry.UserPrincipalName.Trim().ToLowerInvariant()
        if (-not $lookup.ContainsKey($key)) { $lookup[$key] = [Collections.Generic.List[string]]::new() }
        $lookup[$key].Add($entry.Department.Trim().ToLowerInvariant())
    }
    $departments = @{}
    $quarantine = [Collections.Generic.List[object]]::new()
    $identifiers = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $sourceKeys = @{}
    foreach ($row in $Source) {
        foreach ($value in @($row.'Display Name', $row.'User Principal Name')) {
            if (-not [string]::IsNullOrWhiteSpace($value)) { [void]$identifiers.Add($value); [void]$identifiers.Add($value.Trim()) }
        }
        $key = $row.'User Principal Name'.Trim().ToLowerInvariant()
        if (-not $sourceKeys.ContainsKey($key)) { $sourceKeys[$key] = 0 }
        $sourceKeys[$key]++
    }
    $ids = @{}
    foreach ($row in $Source) {
        $key = $row.'User Principal Name'.Trim().ToLowerInvariant()
        $reasons = [Collections.Generic.List[string]]::new()
        $department = ''
        if ([string]::IsNullOrWhiteSpace($key)) { $reasons.Add('EmptyUPN') }
        elseif (-not $lookup.ContainsKey($key)) { $reasons.Add('UnmatchedUPN') }
        else {
            $distinct = @($lookup[$key] | Select-Object -Unique)
            if ('' -in $distinct) { $reasons.Add('EmptyDepartment') }
            if ($distinct.Count -gt 1) { $reasons.Add('ConflictingDepartments') }
            if ($reasons.Count -eq 0) { $department = $distinct[0] }
        }
        if ($sourceKeys[$key] -gt 1) { $reasons.Add('DuplicateSourceUPN') }
        if ($reasons.Count -gt 0) {
            $privateRow = [ordered]@{}
            foreach ($property in $row.PSObject.Properties) { $privateRow[$property.Name] = $property.Value }
            $privateRow['QuarantineReason'] = $reasons -join ';'
            $quarantine.Add([pscustomobject]$privateRow)
            continue
        }
        $id = Get-AnonymousId $key $Salt
        if ($ids.ContainsKey($id) -and $ids[$id] -cne $key) { throw '匿名 ID が衝突しました。公開を停止します。' }
        $ids[$id] = $key
        $publicRow = [ordered]@{}
        foreach ($header in $PublicHeaders) {
            $publicRow[$header] = switch ($header) {
                'Department' { $department }
                'Anonymous ID' { $id }
                default { $row.PSObject.Properties[$header].Value }
            }
        }
        if (-not $departments.ContainsKey($department)) { $departments[$department] = [Collections.Generic.List[object]]::new() }
        $departments[$department].Add([pscustomobject]$publicRow)
    }
    [pscustomobject]@{ Departments = $departments; Quarantine = $quarantine; Identifiers = $identifiers }
}

function Assert-PublicReport {
    <#
    .SYNOPSIS
    公開前の検査。列名と列順が許可リストと一致し、どのセルにも @ がなく、元の表示名と UPN が残っていないこと。
    #>
    [CmdletBinding()]
    param([object[]]$Rows, [string[]]$Headers, $Identifiers, [string]$CsvText)
    foreach ($row in $Rows) {
        $properties = @($row.PSObject.Properties)
        if ($properties.Count -ne $Headers.Count) { throw '公開前の検査: 列数が想定と異なります。' }
        for ($i = 0; $i -lt $Headers.Count; $i++) {
            if ($properties[$i].Name -cne $Headers[$i]) { throw '公開前の検査: 列が許可リストと異なります。' }
            $value = [string]$properties[$i].Value
            if ($value.Contains('@')) { throw '公開前の検査: セルに @ が含まれています。' }
            foreach ($identifier in $Identifiers) {
                if ($value.Contains($identifier, [StringComparison]::OrdinalIgnoreCase)) {
                    throw '公開前の検査: セルに、元の表示名または UPN が残っています。'
                }
            }
        }
    }
    foreach ($identifier in $Identifiers) {
        if ($CsvText.Contains($identifier, [StringComparison]::OrdinalIgnoreCase)) {
            throw '公開前の検査: CSV の文字列に、元の表示名または UPN が残っています。'
        }
    }
}

function Get-CsvBytes {
    [CmdletBinding()]
    param([object[]]$Rows, [Parameter(Mandatory)][string[]]$Headers)
    $lines = if ($Rows.Count -gt 0) { @($Rows | ConvertTo-Csv -NoTypeInformation) } else {
        $empty = [ordered]@{}
        foreach ($header in $Headers) { $empty[$header] = '' }
        @(([pscustomobject]$empty | ConvertTo-Csv -NoTypeInformation)[0])
    }
    $encoding = [Text.UTF8Encoding]::new($true)
    , ([byte[]]($encoding.GetPreamble() + $encoding.GetBytes(($lines -join "`r`n") + "`r`n")))
}

function Write-VerifiedCsv {
    <#
    .SYNOPSIS
    一時ファイルへ書き、読み戻して列順と行数（と、指定があれば公開前の検査）を確認してから、確定する。
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][string[]]$Headers,
          [Parameter(Mandatory)][int]$ExpectedRows, $Identifiers, [switch]$Overwrite)
    $temporary = Join-Path (Split-Path -Parent $Path) ('.write-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllBytes($temporary, $Bytes)
        $saved = @(Read-ReportCsv $temporary $Headers)
        if ($saved.Count -ne $ExpectedRows) { throw '保存した CSV の行数が、想定と一致しません。' }
        if ($null -ne $Identifiers) {
            Assert-PublicReport $saved $Headers $Identifiers ([IO.File]::ReadAllText($temporary, [Text.Encoding]::UTF8))
        }
        [IO.File]::Move($temporary, $Path, [bool]$Overwrite)
    } finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary }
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
        [pscustomobject]@{
            Department = $department
            Users = $rows.Count
            ActiveUsers = $active
            TotalPrompts = $prompts
            PromptsPerUser = [Math]::Round($prompts / [Math]::Max(1, $rows.Count), 2)
            ActiveDaysPerUser = [Math]::Round($days / [Math]::Max(1, $rows.Count), 2)
        }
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
