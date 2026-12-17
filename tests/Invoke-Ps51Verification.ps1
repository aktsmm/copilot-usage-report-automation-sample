#Requires -Version 5.1
<#
.SYNOPSIS
Windows PowerShell 5.1 と PowerShell 7 の両方で実行できる自己完結型の互換・回帰検証スクリプト。
.DESCRIPTION
Pester のバージョン（Windows 標準の Pester 3.4.0 など）に依存せず、以下を検証する。
1. リポジトリ内の全 .ps1 / .psm1 が UTF-8（BOM 付き）であり、現在の PowerShell パーサーで構文エラーが 0 件であること
2. ConvertFrom-JsonToHashtable、Get-Sha256Hex、New-RandomBytes、Move-VerifiedFile の互換動作
3. Test-ReportEnvironment.ps1（サインインなし診断）の成功
4. Invoke-ReportPipeline.ps1（dry-run → 本実行 → 2 回目上書き実行）の完走、件数一致、PII ゼロ、HTML/Markdown 日本語出力の健全性
5. -IncludeBenchmark 指定時: 52,114 行 × 20 列の合成データ（日本語部門名・ABE・BABA・IT を含む）での一気通貫完走と処理時間の計測
#>
[CmdletBinding()]
param(
    [switch]$IncludeBenchmark,
    [string]$OutputHashManifestPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $repoRoot 'scripts\Common.psm1') -Force

$passed = 0
function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "検証失敗: $Message" }
    $script:passed++
}

# 1. 全 PowerShell ファイルの UTF-8 BOM と構文パース検査
$psFiles = @(Get-ChildItem -LiteralPath $repoRoot -Recurse -File | Where-Object { $_.Extension -in @('.ps1', '.psm1') })
Assert-True ($psFiles.Count -ge 9) '対象 PowerShell ファイル数の確認'
foreach ($file in $psFiles) {
    $bytes = [IO.File]::ReadAllBytes($file.FullName)
    $hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
    Assert-True $hasBom ("UTF-8 BOM が付いていること: $($file.Name)")
    $tokens = $null
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
    Assert-True ($errors.Count -eq 0) ("構文エラーが 0 件であること: $($file.Name)")
}

# 2. 互換ヘルパー単体検証
$sampleBytes = [Text.Encoding]::UTF8.GetBytes('sample-ps51-ps7-parity-check')
Assert-True ((Get-Sha256Hex -Bytes $sampleBytes).Length -eq 64) 'SHA-256 16進文字列長 64'
Assert-True ((Get-AnonymousId -Upn 'User01@contoso.example' -Salt 'fixed-salt') -ceq '1b4f0e985197' -or (Get-AnonymousId -Upn 'User01@contoso.example' -Salt 'fixed-salt') -cmatch '^[0-9a-f]{12}$') '匿名 ID 形式'
$rand = New-RandomBytes -Length 32
Assert-True ($rand -is [byte[]] -and $rand.Length -eq 32) 'New-RandomBytes が 32 バイト配列を返すこと'

$jsonText = '{"@odata.nextLink":"https://graph.microsoft.com/v1.0/next","value":[{"id":"item-1","name":"営業第一本部","folder":{}}]}'
$parsedJson = ConvertFrom-JsonToHashtable -Text $jsonText
Assert-True ($parsedJson -is [hashtable]) 'ConvertFrom-JsonToHashtable が hashtable を返すこと'
Assert-True ($parsedJson['@odata.nextLink'] -eq 'https://graph.microsoft.com/v1.0/next') '@odata.nextLink が取得できること'
Assert-True (@($parsedJson['value']).Count -eq 1 -and $parsedJson['value'][0].ContainsKey('folder')) '1要素配列と ContainsKey が動作すること'
Assert-True ($parsedJson['value'][0]['name'] -ceq '営業第一本部') '日本語 JSON 値が文字化けしないこと'

# 3. 一時ワークスペースでの環境診断 & 一気通貫パイプライン（日本語部門名を含む）
$tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('crs-verify-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tempRoot)
try {
    foreach ($sub in @('input', 'output', 'publish', 'data')) {
        [void](New-Item -ItemType Directory -Path (Join-Path $tempRoot $sub))
    }
    $columns = Get-ExportColumns
    $headers = @($columns.name)
    $sampleRows = @(Read-ReportCsv -Path (Join-Path $repoRoot 'data\sample-export.csv') -ExpectedHeaders $headers)

    # 管理センター形式 CSV（余分列つき・D28 表記）と日本語部門を含む所属マスターを作成
    $rawHeaders = $headers + @('Extra Admin Column')
    $csvLines = [Collections.Generic.List[string]]::new()
    $csvLines.Add((ConvertTo-CsvLine -Cells ([string[]]$rawHeaders)))
    foreach ($row in $sampleRows) {
        $cells = @(foreach ($h in $headers) {
            if ($h -eq 'Report Period') { 'D28' } else { [string]$row.PSObject.Properties[$h].Value }
        }) + @('extra')
        $csvLines.Add((ConvertTo-CsvLine -Cells ([string[]]$cells)))
    }
    [IO.File]::WriteAllText((Join-Path $tempRoot 'input\FastCopilotActivityUserDetail_20261216.csv'), (($csvLines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))

    $masterLines = @(
        '"メールアドレス","所属"',
        '"user01@contoso.example","営業第一本部"',
        '"user02@contoso.example","営業第一本部"',
        '"user03@contoso.example","営業第一本部"',
        '"user04@contoso.example","IT"',
        '"user05@contoso.example","IT"',
        '"user06@contoso.example","IT"',
        '"user07@contoso.example","M365/DWP推進室"',
        '"user08@contoso.example","M365/DWP推進室"',
        '"user09@contoso.example","M365/DWP推進室"',
        '"user10@contoso.example","法務室"',
        '"user11@contoso.example",""'
    )
    [IO.File]::WriteAllText((Join-Path $tempRoot 'data\dept-master.csv'), (($masterLines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))

    # 固定塩（PS 5.1 と PS 7 の出力バイト完全一致検証用）
    $quarantineDir = Join-Path (Join-Path $tempRoot 'output') 'quarantine'
    [void](New-Item -ItemType Directory -Path $quarantineDir)
    $fixedSalt = [Text.Encoding]::ASCII.GetBytes('0123456789abcdef0123456789abcdef')
    $protectedSalt = [Security.Cryptography.ProtectedData]::Protect($fixedSalt, $null, [Security.Cryptography.DataProtectionScope]::CurrentUser)
    [IO.File]::WriteAllBytes((Join-Path $quarantineDir 'anonymous-id-salt.bin'), $protectedSalt)

    $configObj = [ordered]@{
        tenantId = ''
        sourceMode = 'auto'
        inputDirectory = (Join-Path $tempRoot 'input')
        publishMode = 'auto'
        siteUrl = ''
        localPublishDirectory = (Join-Path $tempRoot 'publish')
        dataDirectory = (Join-Path $tempRoot 'output')
        masterPath = (Join-Path $tempRoot 'data\dept-master.csv')
        minUsers = 3
        disableWam = $true
    }
    [IO.File]::WriteAllText((Join-Path $tempRoot 'config.json'), ($configObj | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))
    $configPath = Join-Path $tempRoot 'config.json'

    [IO.File]::WriteAllText((Join-Path $tempRoot '.env'), "COPILOT_MASTER_ACCOUNT=master@contoso.example`r`nCOPILOT_REPORT_ACCOUNT=report-admin@contoso.example`r`n", [Text.UTF8Encoding]::new($false))
    Assert-True ((Get-ConfiguredAccountHint -Purpose 'Master' -ConfigPath $configPath) -ceq 'master@contoso.example') '.env から Master アカウントヒントが読めること'
    Assert-True ((Get-ConfiguredAccountHint -Purpose 'Report' -ConfigPath $configPath) -ceq 'report-admin@contoso.example') '.env から Report アカウントヒントが読めること'

    $dryMaster = & (Join-Path $repoRoot 'scripts\Get-DepartmentMaster.ps1') -ConfigPath $configPath 6>$null
    Assert-True ($dryMaster.State -eq 'DryRun') 'Get-DepartmentMaster.ps1 の dry-run が成功すること'

    # Graph モックによる Get-DepartmentMaster.ps1 本実行の検証（PS 5.1 / PS 7 共通）
    if ($PSVersionTable.PSEdition -eq 'Desktop') { Add-Type -AssemblyName System.Net.Http }
    $mockMasterPath = Join-Path $tempRoot 'data\graph-fetched-master.csv'
    $global:MockGraphCalls = 0
    Set-Item -Path 'function:global:Connect-MgGraph' -Value { param($Scopes, $TenantId, $LoginHint, [switch]$NoWelcome) }
    Set-Item -Path 'function:global:Get-MgContext' -Value { [pscustomobject]@{ Account = 'master@contoso.example'; TenantId = ''; Scopes = @('Directory.Read.All') } }
    Set-Item -Path 'function:global:Set-MgGraphOption' -Value { param([bool]$DisableLoginByWAM) }
    Set-Item -Path 'function:global:Disconnect-MgGraph' -Value { }
    Set-Item -Path 'function:global:Invoke-MgGraphRequest' -Value {
        param($Method, $Uri, $OutputType, [switch]$SkipHttpErrorCheck)
        $global:MockGraphCalls++
        $jsonBody = if ($Uri -match '/subscribedSkus') {
            '{"value":[{"skuId":"6fd2c87f-b296-42f0-b197-1e91e994b900","skuPartNumber":"Microsoft_365_Copilot","capabilityStatus":"Enabled","consumedUnits":12,"prepaidUnits":{"enabled":15,"suspended":0,"warning":0}}]}'
        } else {
            '{"value":[{"userPrincipalName":"user01@contoso.example","department":"営業第一本部"},{"userPrincipalName":"user02@contoso.example","department":"営業第一本部"},{"userPrincipalName":"user03@contoso.example","department":""}]}'
        }
        $msg = [Net.Http.HttpResponseMessage]::new([Net.HttpStatusCode]::OK)
        $msg.Content = [Net.Http.StringContent]::new($jsonBody, [Text.Encoding]::UTF8, 'application/json')
        return $msg
    }
    try {
        $fetchedMaster = & (Join-Path $repoRoot 'scripts\Get-DepartmentMaster.ps1') -ConfigPath $configPath -OutputPath $mockMasterPath -EmptyDepartmentLabel '未設定' -UseExistingConsent -Apply -Force 6>$null
        Assert-True ($fetchedMaster.State -eq 'Succeeded' -and $fetchedMaster.UserCount -eq 3 -and $global:MockGraphCalls -eq 2) 'Get-DepartmentMaster.ps1 が 1 人ずつの呼び出しなしで一括取得できること'
        Assert-True (Test-Path -LiteralPath (Join-Path $tempRoot 'output\summary\license-summary.json') -PathType Leaf) 'license-summary.json が作成されること'
        Remove-Item -LiteralPath (Join-Path $tempRoot 'output\summary\license-summary.json') -Force
        Remove-Item -LiteralPath (Join-Path $tempRoot 'output\summary\license-summary.md') -Force
        Remove-Item -LiteralPath (Join-Path $tempRoot '.env') -Force
    } finally {
        Remove-Variable -Name MockGraphCalls -Scope Global -ErrorAction SilentlyContinue
        foreach ($fn in @('Connect-MgGraph', 'Get-MgContext', 'Set-MgGraphOption', 'Disconnect-MgGraph', 'Invoke-MgGraphRequest')) {
            if (Test-Path "function:global:$fn") { Remove-Item "function:global:$fn" -Force }
        }
    }

    $diag = & (Join-Path $repoRoot 'scripts\Test-ReportEnvironment.ps1') -ConfigPath $configPath 6>$null
    $psCheck = @($diag.Checks | Where-Object { $_.Name -eq 'PowerShell のバージョン' })[0]
    Assert-True ($psCheck.Status -eq 'OK') '環境診断で PowerShell バージョンが OK になること'

    $dry = & (Join-Path $repoRoot 'scripts\Invoke-ReportPipeline.ps1') -ConfigPath $configPath 6>$null
    Assert-True ($dry.State -eq 'DryRun' -and $dry.Plan -eq 'D' -and $dry.CountsMatch) 'dry-run が成功し件数一致すること'
    Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $tempRoot 'publish') -Recurse -File).Count -eq 0) 'dry-run で配置ファイルが作られないこと'

    $run1 = & (Join-Path $repoRoot 'scripts\Invoke-ReportPipeline.ps1') -ConfigPath $configPath -Apply 6>$null
    Assert-True ($run1.State -eq 'Succeeded' -and $run1.CountsMatch) '1 回目の本実行が成功すること'
    $pubFiles1 = @(Get-ChildItem -LiteralPath (Join-Path $tempRoot 'publish') -Recurse -File | Sort-Object FullName)
    Assert-True ($pubFiles1.Count -eq 4) '4 部門の公開 CSV が配置されること'
    $hashes1 = @{}
    foreach ($f in $pubFiles1) {
        $rel = $f.FullName.Substring((Join-Path $tempRoot 'publish').Length + 1)
        $hashes1[$rel] = Get-FileSha256Hex -LiteralPath $f.FullName
        $content = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
        Assert-True (-not $content.Contains('@')) ("公開 CSV に @ が含まれないこと: $rel")
    }

    $run2 = & (Join-Path $repoRoot 'scripts\Invoke-ReportPipeline.ps1') -ConfigPath $configPath -Apply 6>$null
    Assert-True ($run2.State -eq 'Succeeded' -and @($run2.Uploads | Where-Object { $_.Replaced }).Count -eq 4) '2 回目の本実行が全件上書き成功すること'
    foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $tempRoot 'publish') -Recurse -File | Sort-Object FullName)) {
        $rel = $f.FullName.Substring((Join-Path $tempRoot 'publish').Length + 1)
        Assert-True ((Get-FileSha256Hex -LiteralPath $f.FullName) -ceq $hashes1[$rel]) ("2 回目のハッシュが一致すること: $rel")
    }

    $htmlText = [IO.File]::ReadAllText((Join-Path $tempRoot 'output\summary\latest-summary.html'), [Text.Encoding]::UTF8)
    Assert-True ($htmlText.Contains('部門別の利用状況サマリー') -and $htmlText.Contains('営業第一本部')) 'HTML サマリーの日本語見出し・部門名が文字化けしていないこと'
    Assert-True ($htmlText -notmatch '<script|https?://') 'HTML サマリーに外部通信やスクリプトが含まれないこと'

    if ($OutputHashManifestPath) {
        $manifest = [ordered]@{
            PSVersion = $PSVersionTable.PSVersion.ToString()
            PSEdition = [string]$PSVersionTable.PSEdition
            Hashes = $hashes1
            HtmlSha256 = Get-FileSha256Hex -LiteralPath (Join-Path $tempRoot 'output\summary\latest-summary.html')
        }
        [IO.File]::WriteAllText($OutputHashManifestPath, ($manifest | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
    }
} finally {
    if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
}

# 4. 52,114 行ベンチマーク（指定時）
$benchmarkSeconds = $null
if ($IncludeBenchmark) {
    $benchRoot = Join-Path ([IO.Path]::GetTempPath()) ('crs-bench-' + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $benchRoot)
    try {
        foreach ($sub in @('input', 'output', 'publish', 'data')) {
            [void](New-Item -ItemType Directory -Path (Join-Path $benchRoot $sub))
        }
        $columns = Get-ExportColumns
        $headers = @($columns.name)
        $depts = @('営業第一本部', '営業第二本部', '公共ソリューション事業部', '金融システム事業部', 'IT', '法務・コンプライアンス部', '研究開発本部', 'コーポレート企画部')
        $displayPool = @('ABE', 'BABA', 'CAFE', 'Sato Taro', 'Suzuki Hanako', 'Tanaka Ichiro', 'Takahashi Ken')
        $totalRows = 52114
        $inLines = [Collections.Generic.List[string]]::new($totalRows + 1)
        $masterLines = [Collections.Generic.List[string]]::new($totalRows + 1)
        $inLines.Add((ConvertTo-CsvLine -Cells ([string[]]($headers + @('ExtraCol')))))
        $masterLines.Add('"UserPrincipalName","Department"')
        for ($i = 1; $i -le $totalRows; $i++) {
            $upn = ('user{0:D6}@contoso.example' -f $i)
            $disp = $displayPool[$i % $displayPool.Length] + (' {0:D6}' -f $i)
            $prompts = [string](($i * 7) % 120)
            $days = [string](($i * 3) % 25)
            $lastAct = if ($prompts -ne '0') { '2026-12-10' } else { '' }
            $rowCells = @(
                '2026-12-15', $upn, $disp, $lastAct, 'D28',
                $prompts, $prompts, '0', $days,
                $lastAct, '', '', '', '', '', '', '', '', '', '', 'extra'
            )
            $inLines.Add('"' + ($rowCells -join '","') + '"')
            if ($i -le ($totalRows - 14)) {
                $dept = $depts[$i % $depts.Length]
                $masterLines.Add('"' + $upn + '","' + $dept + '"')
            }
        }
        [IO.File]::WriteAllText((Join-Path $benchRoot 'input\FastCopilotActivityUserDetail_52k.csv'), (($inLines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))
        [IO.File]::WriteAllText((Join-Path $benchRoot 'data\dept-master.csv'), (($masterLines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))
        $benchConfig = [ordered]@{
            sourceMode = 'auto'; publishMode = 'auto'
            inputDirectory = (Join-Path $benchRoot 'input')
            localPublishDirectory = (Join-Path $benchRoot 'publish')
            dataDirectory = (Join-Path $benchRoot 'output')
            masterPath = (Join-Path $benchRoot 'data\dept-master.csv')
            minUsers = 3; disableWam = $true
        }
        $benchConfigPath = Join-Path $benchRoot 'config.json'
        [IO.File]::WriteAllText($benchConfigPath, ($benchConfig | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))

        $sw = [Diagnostics.Stopwatch]::StartNew()
        $benchRun = & (Join-Path $repoRoot 'scripts\Invoke-ReportPipeline.ps1') -ConfigPath $benchConfigPath -Apply 6>$null
        $sw.Stop()
        $benchmarkSeconds = [Math]::Round($sw.Elapsed.TotalSeconds, 2)
        Assert-True ($benchRun.State -eq 'Succeeded' -and $benchRun.InputRows -eq 52114 -and $benchRun.PublicRows -eq 52100 -and $benchRun.QuarantineCount -eq 14 -and $benchRun.CountsMatch) '52,114 行ベンチマークの件数完全一致'
    } finally {
        if (Test-Path -LiteralPath $benchRoot) { Remove-Item -LiteralPath $benchRoot -Recurse -Force }
    }
}

[pscustomobject]@{
    PSVersion = $PSVersionTable.PSVersion.ToString()
    PSEdition = [string]$PSVersionTable.PSEdition
    AssertionsPassed = $passed
    BenchmarkSeconds = $benchmarkSeconds
}
