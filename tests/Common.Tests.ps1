#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.5.0' }
# 架空のデータだけを使う。サインイン、Graph の呼び出し、実データの読み取りはしない。
BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'scripts/Common.psm1') -Force
    foreach ($name in 'Invoke-MgGraphRequest', 'Connect-MgGraph', 'Get-MgContext', 'Disconnect-MgGraph') {
        if (-not (Get-Command $name -ErrorAction SilentlyContinue)) { Set-Item -Path "function:global:$name" -Value { } }
    }
    if (-not (Get-Command Set-MgGraphOption -ErrorAction SilentlyContinue)) { Set-Item -Path 'function:global:Set-MgGraphOption' -Value { param([bool]$DisableLoginByWAM) } }
    $script:Columns = Get-ExportColumns
    $script:Headers = @($script:Columns.name)
    $script:PublicHeaders = @($script:Headers | Where-Object { $_ -cnotin @('Display Name', 'User Principal Name') }) + @('Department', 'Anonymous ID')
    $script:Sample = @(Read-ReportCsv (Join-Path $script:Root 'data/sample-export.csv') $script:Headers)
    $script:Master = @(Read-ReportCsv (Join-Path $script:Root 'data/dept-master.sample.csv') @('UserPrincipalName', 'Department'))
    function script:New-TempDirectory { $p = Join-Path ([IO.Path]::GetTempPath()) ('crs-' + [guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory -Path $p); $p }
    # 管理センターの生ファイルを模した CSV（余分な列が 1 列、Report Period は D28）を書く。
    function script:Write-ManualCsv([string]$Path, [switch]$Bom, [switch]$Unquoted) {
        $header = @($script:Headers) + 'Extra Column'
        $lines = [Collections.Generic.List[string]]::new()
        $lines.Add($(if ($Unquoted) { $header -join ',' } else { ConvertTo-CsvLine -Cells ([string[]]$header) }))
        foreach ($row in $script:Sample) {
            $cells = @(foreach ($h in $script:Headers) { if ($h -eq 'Report Period') { 'D28' } else { [string]$row.PSObject.Properties[$h].Value } }) + 'x'
            $lines.Add($(if ($Unquoted) { $cells -join ',' } else { ConvertTo-CsvLine -Cells ([string[]]$cells) }))
        }
        [IO.File]::WriteAllText($Path, (($lines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new([bool]$Bom))
    }
    # スクリプトの通し用の作業フォルダー（入力、出力、配置先、設定）を作る。
    function script:New-ScriptWorkspace([string]$PublishDirectory = '') {
        $work = New-TempDirectory
        foreach ($d in 'input', 'output', 'publish') { [void](New-Item -ItemType Directory -Path (Join-Path $work $d)) }
        Write-ManualCsv -Path (Join-Path $work 'input/FastCopilotActivityUserDetail_20261215.csv') -Bom
        $config = @{ dataDirectory = (Join-Path $work 'output'); masterPath = (Join-Path $script:Root 'data/dept-master.sample.csv')
            inputDirectory = (Join-Path $work 'input'); localPublishDirectory = $(if ($PublishDirectory) { $PublishDirectory } else { (Join-Path $work 'publish') }); minUsers = 3 }
        ($config | ConvertTo-Json) | Set-Content (Join-Path $work 'config.json')
        [pscustomobject]@{ Work = $work; Config = (Join-Path $work 'config.json'); Out = (Join-Path $work 'output'); Publish = (Join-Path $work 'publish'); Input = (Join-Path $work 'input') }
    }
}

Describe 'Get-ExportColumns' {
    It '20 列で、列順が 1 から 20 になっている' {
        $script:Columns.Count | Should -Be 20
        $script:Columns[0].name | Should -Be 'Report Refresh Date'
        $script:Columns[19].name | Should -Be 'Last activity date of Edge (UTC)'
    }
}

Describe 'Get-ReportConfig' {
    It '相対パスをリポジトリのルートからの絶対パスにし、tenantId の初期値は空にする' {
        $dir = New-TempDirectory
        '{ "tenantId": "00000000-0000-0000-0000-000000000000", "siteUrl": "https://x.example/sites/a", "dataDirectory": "./out", "minUsers": 4 }' | Set-Content (Join-Path $dir 'c.json')
        $config = Get-ReportConfig -Path (Join-Path $dir 'c.json')
        $config.TenantId | Should -Be ''
        $config.DataDirectory | Should -Be (Join-Path $script:Root 'out')
        $config.MinUsers | Should -Be 4
        $config.UploadScopes | Should -Be @('Files.ReadWrite.All')
        $config.SourceMode | Should -Be 'auto'
        $config.PublishMode | Should -Be 'auto'
        $config.DisableWam | Should -BeTrue
    }
    It 'sourceMode と publishMode が不正なら、選べる値を示して停止する' {
        $dir = New-TempDirectory
        '{ "sourceMode": "x" }' | Set-Content (Join-Path $dir 'a.json')
        '{ "publishMode": "y" }' | Set-Content (Join-Path $dir 'b.json')
        { Get-ReportConfig -Path (Join-Path $dir 'a.json') } | Should -Throw '*localCsv*'
        { Get-ReportConfig -Path (Join-Path $dir 'b.json') } | Should -Throw '*localFolder*'
    }
    It '設定ファイルがなければ、作り方を示して停止する' {
        { Get-ReportConfig -Path (Join-Path (New-TempDirectory) 'none.json') } | Should -Throw '*config.sample.json*'
    }
}

Describe 'ConvertTo-ExportRows' {
    BeforeAll {
        function script:New-GraphCsv([switch]$DropExcel, [string]$Period = '28') {
            $names = foreach ($c in $script:Columns) { $c.candidates[0] }
            if ($DropExcel) { $names = $names | Where-Object { $_ -ne 'Excel Copilot Last Activity Date' } }
            $names += 'Copilot Agent Last Activity Date'
            $header = ($names | ForEach-Object { '"' + $_ + '"' }) -join ','
            $values = foreach ($n in $names) { if ($n -eq 'Report Period') { $Period } elseif ($n -eq 'User Principal Name') { 'a@contoso.example' } else { 'x' } }
            $header + "`r`n" + (($values | ForEach-Object { '"' + $_ + '"' }) -join ',')
        }
    }
    It 'Graph の列名を、現行 CSV の 20 列・列順に変換し、余分な列は含めない' {
        $rows = @(ConvertTo-ExportRows -CsvText (New-GraphCsv) -Columns $script:Columns)
        $rows.Count | Should -Be 1
        @($rows[0].PSObject.Properties.Name) | Should -Be $script:Headers
        $rows[0].'Last activity date of Excel Copilot (UTC)' | Should -Be 'x'
    }
    It '対応する列がなければ、値を作らずに停止する' {
        { ConvertTo-ExportRows -CsvText (New-GraphCsv -DropExcel) -Columns $script:Columns } | Should -Throw '*Excel*'
    }
    It '期間が 28 日以外なら停止する' {
        { ConvertTo-ExportRows -CsvText (New-GraphCsv -Period '7') -Columns $script:Columns } | Should -Throw '*28*'
    }
}

Describe 'Get-AnonymousId' {
    It '部門別の出力の匿名 ID は、一括処理（ASCII）でも、非 ASCII の UPN が混じる場合でも、Get-AnonymousId と同じ値になる' {
        foreach ($upns in @(@('A@contoso.example', 'b@contoso.example'), @('A@contoso.example', 'ü@contoso.example'))) {
            $rows = @(foreach ($u in $upns) { $r = $script:Sample[0].PSObject.Copy(); $r.'User Principal Name' = $u; $r.'Display Name' = 'n' + $u; $r })
            $master = @(foreach ($u in $upns) { [pscustomobject]@{ UserPrincipalName = $u; Department = 'D' } })
            $plan = Get-DepartmentPlan $rows $master $script:PublicHeaders 'salty'
            $ids = @($plan.Departments['D'] | ForEach-Object { $_.'Anonymous ID' })
            $ids | Should -Be @($upns | ForEach-Object { Get-AnonymousId $_ 'salty' })
        }
    }
    It '12 桁の 16 進数で、同じ入力と塩なら同じ値、塩が違えば別の値、大文字小文字は区別しない' {
        $a = Get-AnonymousId 'A@contoso.example' 'salt1'
        $a | Should -Match '^[0-9a-f]{12}$'
        Get-AnonymousId 'a@contoso.example' 'salt1' | Should -Be $a
        Get-AnonymousId 'a@contoso.example' 'salt2' | Should -Not -Be $a
    }
}

Describe 'Get-DepartmentPlan' {
    BeforeAll { $script:Plan = Get-DepartmentPlan $script:Sample $script:Master $script:PublicHeaders 'test-salt' }
    It '公開用と隔離の合計が、入力の件数と一致する' {
        $public = ($script:Plan.Departments.Values | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum
        ($public + $script:Plan.Quarantine.Count) | Should -Be $script:Sample.Count
    }
    It '部門名は、所属の一覧の表記のまま（比較だけ、大文字小文字を区別しない）で、部門ごとの人数が正しい' {
        (@($script:Plan.Departments.Keys) -ccontains 'Sales') | Should -BeTrue
        (@($script:Plan.Departments.Keys) -ccontains 'sales') | Should -BeFalse
        $script:Plan.Departments['sales'].Count | Should -Be 4
        $script:Plan.Departments['engineering'].Count | Should -Be 5
        $script:Plan.Departments['legal'].Count | Should -Be 1
    }
    It '部門が空欄の人と、所属の一覧にない人は、理由つきで隔離する' {
        $reasons = @($script:Plan.Quarantine | ForEach-Object { $_.QuarantineReason })
        $reasons | Should -Contain 'EmptyDepartment'
        @($reasons | Where-Object { $_ -eq 'UnmatchedUPN' }).Count | Should -Be 2
    }
    It '公開用の行は、表示名と UPN の列がなく、Department と Anonymous ID がある' {
        $row = $script:Plan.Departments['sales'][0]
        @($row.PSObject.Properties.Name) | Should -Be $script:PublicHeaders
        $row.PSObject.Properties.Name | Should -Not -Contain 'User Principal Name'
    }
    It '同じ人が 2 回出れば、隔離する' {
        $dup = @($script:Sample[0], $script:Sample[0])
        $plan = Get-DepartmentPlan $dup $script:Master $script:PublicHeaders 'test-salt'
        $plan.Quarantine.Count | Should -Be 2
        $plan.Quarantine[0].QuarantineReason | Should -Match 'DuplicateSourceUPN'
    }
}

Describe 'Assert-PublicReport' {
    BeforeAll {
        $script:Plan2 = Get-DepartmentPlan $script:Sample $script:Master $script:PublicHeaders 'test-salt'
        $script:Rows = @($script:Plan2.Departments['sales'].ToArray())
    }
    It '正しい公開用の行は、通る' {
        { Assert-PublicReport $script:Rows $script:PublicHeaders $script:Plan2.Identifiers 'ok' } | Should -Not -Throw
    }
    It 'セルに @ があれば、停止する' {
        $bad = $script:Rows[0].PSObject.Copy(); $bad.Department = 'a@b'
        { Assert-PublicReport @($bad) $script:PublicHeaders $script:Plan2.Identifiers 'ok' } | Should -Throw '*@*'
    }
    It '元の表示名が残っていれば、停止する' {
        $bad = $script:Rows[0].PSObject.Copy(); $bad.Department = 'Sample User 01'
        { Assert-PublicReport @($bad) $script:PublicHeaders $script:Plan2.Identifiers 'ok' } | Should -Throw '*表示名*'
    }
    It '列の順序が違えば、停止する' {
        $reordered = [pscustomobject][ordered]@{ 'Anonymous ID' = 'x'; 'Report Refresh Date' = 'y' }
        { Assert-PublicReport @($reordered) $script:PublicHeaders $script:Plan2.Identifiers 'ok' } | Should -Throw
    }
}

Describe 'Write-VerifiedCsv' {
    It '書き込んで読み戻し、既存のファイルは、-Overwrite がなければ上書きしない' {
        $dir = New-TempDirectory; $path = Join-Path $dir 'a.csv'
        $rows = @($script:Plan2.Departments['sales'].ToArray())
        $bytes = Get-CsvBytes $rows $script:PublicHeaders
        Write-VerifiedCsv -Path $path -Bytes $bytes -Headers $script:PublicHeaders -ExpectedRows $rows.Count
        (Read-ReportCsv $path $script:PublicHeaders).Count | Should -Be $rows.Count
        { Write-VerifiedCsv -Path $path -Bytes $bytes -Headers $script:PublicHeaders -ExpectedRows $rows.Count } | Should -Throw
        { Write-VerifiedCsv -Path $path -Bytes $bytes -Headers $script:PublicHeaders -ExpectedRows $rows.Count -Overwrite } | Should -Not -Throw
        Get-ChildItem $dir -Force -Filter '*.tmp' | Should -BeNullOrEmpty
    }
    It '行数が合わなければ、停止し、一時ファイルを残さない' {
        $dir = New-TempDirectory
        $bytes = Get-CsvBytes @($script:Plan2.Departments['sales'].ToArray()) $script:PublicHeaders
        { Write-VerifiedCsv -Path (Join-Path $dir 'b.csv') -Bytes $bytes -Headers $script:PublicHeaders -ExpectedRows 99 } | Should -Throw
        Get-ChildItem $dir -Force | Should -BeNullOrEmpty
    }
}

Describe '集計と順位' {
    BeforeAll {
        $plan = Get-DepartmentPlan $script:Sample $script:Master $script:PublicHeaders 'test-salt'
        $script:Stats = @(Get-DepartmentStats -RowsByDepartment $plan.Departments)
    }
    It '部門ごとの利用者数とプロンプト数を、数え間違えない' {
        $sales = $script:Stats | Where-Object Department -eq 'sales'
        $sales.Users | Should -Be 4
        $expected = ($script:Sample | Where-Object { $_.'User Principal Name' -in 'user01@contoso.example', 'user02@contoso.example', 'user03@contoso.example', 'user04@contoso.example' } |
            ForEach-Object { [int]$_.'Prompts submitted for All Apps' } | Measure-Object -Sum).Sum
        $sales.TotalPrompts | Should -Be $expected
    }
    It '上位 3 は、プロンプト数の降順で、利用者が少ない部門を含めない' {
        $top = @(Get-DepartmentRanking -Stats $script:Stats -MinUsers 3)
        $top.Count | Should -Be 3
        $top.Department | Should -Not -Contain 'legal'
        $top[0].TotalPrompts | Should -BeGreaterOrEqual $top[1].TotalPrompts
    }
    It '前回から伸びた部門だけを、伸び率の降順で返し、前回が少ない部門と少数部門は除く' {
        $previous = @(
            [pscustomobject]@{ Department = 'sales'; TotalPrompts = 100; Users = 4 },
            [pscustomobject]@{ Department = 'engineering'; TotalPrompts = 5; Users = 5 },
            [pscustomobject]@{ Department = 'finance'; TotalPrompts = 100000; Users = 3 }
        )
        $current = @(
            [pscustomobject]@{ Department = 'sales'; TotalPrompts = 150; Users = 4 },
            [pscustomobject]@{ Department = 'engineering'; TotalPrompts = 500; Users = 5 },
            [pscustomobject]@{ Department = 'finance'; TotalPrompts = 10; Users = 3 },
            [pscustomobject]@{ Department = 'legal'; TotalPrompts = 999; Users = 1 }
        )
        $surge = @(Get-DepartmentSurge -Current $current -Previous $previous -MinUsers 3)
        $surge.Count | Should -Be 1
        $surge[0].Department | Should -Be 'sales'
        $surge[0].GrowthRate | Should -Be 0.5
    }
}

Describe 'Invoke-ReportGraphRequest' {
    BeforeEach {
        Mock Start-Sleep { } -ModuleName Common
        $script:Calls = 0
    }
    It '502 のあとに 200 が返れば、再試行して成功する' {
        Mock Invoke-MgGraphRequest {
            $script:Calls++
            $r = [System.Net.Http.HttpResponseMessage]::new($(if ($script:Calls -lt 3) { 502 } else { 200 }))
            $r.Content = [System.Net.Http.StringContent]::new('ok')
            $r
        } -ModuleName Common
        $result = Invoke-ReportGraphRequest -Uri '/me'
        $result.Status | Should -Be 200
        $result.Text | Should -Be 'ok'
        Should -Invoke Invoke-MgGraphRequest -ModuleName Common -Times 3 -Exactly
    }
    It '試行の上限まで 502 が続けば、その応答を返す（成功にはしない）' {
        Mock Invoke-MgGraphRequest { $r = [System.Net.Http.HttpResponseMessage]::new(502); $r.Content = [System.Net.Http.StringContent]::new(''); $r } -ModuleName Common
        (Invoke-ReportGraphRequest -Uri '/me' -MaxAttempts 2).Status | Should -Be 502
        Should -Invoke Invoke-MgGraphRequest -ModuleName Common -Times 2 -Exactly
    }
    It 'Graph 以外の宛先には、送らない' {
        { Invoke-ReportGraphRequest -Uri 'https://example.com/x' } | Should -Throw '*Graph 以外*'
    }
}

Describe 'Connect-ReportGraph' {
    It '必要なスコープが付いていなければ、管理者の同意を案内して停止する' {
        Mock Connect-MgGraph { } -ModuleName Common
        Mock Get-MgContext { [pscustomobject]@{ TenantId = 't'; Scopes = @('User.Read') } } -ModuleName Common
        { Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = '' }) -Scopes @('Reports.Read.All') } | Should -Throw '*管理者の同意*'
    }
    It 'サインインが失敗（タイムアウトなど）したら、管理者の同意を案内して停止する' {
        Mock Connect-MgGraph { throw 'Authentication timed out after 120 seconds' } -ModuleName Common
        { Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = '' }) -Scopes @('Reports.Read.All') } | Should -Throw '*管理者の同意*'
    }
    It 'テナントが違えば、停止する' {
        Mock Connect-MgGraph { } -ModuleName Common
        Mock Get-MgContext { [pscustomobject]@{ TenantId = 'other'; Scopes = @('Reports.Read.All') } } -ModuleName Common
        { Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = 'mine' }) -Scopes @('Reports.Read.All') } | Should -Throw '*tenantId*'
    }
    It '管理者の同意があり、スコープが付いていれば、通る（ほかのスコープが付いていても、停止しない）' {
        Mock Connect-MgGraph { } -ModuleName Common
        Mock Get-MgContext { [pscustomobject]@{ TenantId = 'mine'; Scopes = @('Reports.Read.All', 'User.Read.All') } } -ModuleName Common
        { Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = 'mine' }) -Scopes @('Reports.Read.All') } | Should -Not -Throw
    }
}

Describe '匿名化が有効なデータ（全件が隔離される）' -Skip:(-not $IsWindows) {
    It '公開用が 0 件でも、異常終了せず、全件を隔離する' {
        $work = New-TempDirectory
        $out = Join-Path $work 'output'; [void](New-Item -ItemType Directory -Path $out)
        $lines = Get-Content (Join-Path $script:Root 'data/sample-export.csv') -Encoding UTF8
        $n = 0
        $anon = foreach ($line in $lines) {
            if ($n++ -eq 0) { $line; continue }
            $id = ([guid]::NewGuid().ToString('N'))
            $line -replace '"user\d+@contoso\.example"', ('"' + $id + '"')
        }
        $anon | Set-Content (Join-Path $out 'copilot-usage-user-detail-d28.csv') -Encoding UTF8
        $config = Join-Path $work 'config.json'
        (@{ dataDirectory = $out; masterPath = (Join-Path $script:Root 'data/dept-master.sample.csv'); inputDirectory = (Join-Path $work 'input'); minUsers = 3 } | ConvertTo-Json) | Set-Content $config
        $result = & (Join-Path $script:Root 'scripts/Publish-DepartmentReports.ps1') -ConfigPath $config -Apply -PrepareOnly 3>$null
        $result.State | Should -Be 'Prepared'
        @(Get-ChildItem (Join-Path $out 'department-reports') -Recurse -Filter '*.csv' -ErrorAction SilentlyContinue).Count | Should -Be 0
    }
}

Describe 'スクリプトの通し（サインインなし）' -Skip:(-not $IsWindows) {
    BeforeAll {
        $script:Work = New-TempDirectory
        $out = Join-Path $script:Work 'output'; [void](New-Item -ItemType Directory -Path $out)
        Copy-Item (Join-Path $script:Root 'data/sample-export.csv') (Join-Path $out 'copilot-usage-user-detail-d28.csv')
        $script:ConfigFile = Join-Path $script:Work 'config.json'
        (@{ dataDirectory = $out; masterPath = (Join-Path $script:Root 'data/dept-master.sample.csv'); inputDirectory = (Join-Path $script:Work 'input'); minUsers = 3 } | ConvertTo-Json) | Set-Content $script:ConfigFile
        $script:Out = $out
    }
    It '取得スクリプトは、-Apply なしでは、列対応表の確認だけをして何も保存しない' {
        & (Join-Path $script:Root 'scripts/Get-CopilotReport.ps1') -ConfigPath $script:ConfigFile 6>$null | Should -BeNullOrEmpty
    }
    It '部門別スクリプトは、-Apply なしでは、検査だけをしてファイルを作らない' {
        $result = & (Join-Path $script:Root 'scripts/Publish-DepartmentReports.ps1') -ConfigPath $script:ConfigFile
        $result.State | Should -Be 'ValidatedDryRun'
        Test-Path (Join-Path $script:Out 'department-reports') | Should -BeFalse
    }
    It '-Apply -PrepareOnly で、部門別 CSV と隔離 CSV ができ、公開用に個人情報がない' {
        $result = & (Join-Path $script:Root 'scripts/Publish-DepartmentReports.ps1') -ConfigPath $script:ConfigFile -Apply -PrepareOnly
        $result.State | Should -Be 'Prepared'
        $files = @(Get-ChildItem (Join-Path $script:Out 'department-reports') -Recurse -Filter '*.csv')
        $files.Count | Should -Be 5
        $text = ($files | ForEach-Object { Get-Content $_.FullName -Raw -Encoding UTF8 }) -join ''
        $text | Should -Not -Match '@'
        $text | Should -Not -Match 'Sample User'
        Test-Path (Join-Path $script:Out 'quarantine/copilot-usage-user-detail-d28-quarantine.csv') | Should -BeTrue
    }
    It '2 回実行しても、同じ結果になる（匿名 ID は、塩が保存されているので変わらない）' {
        $file = Join-Path $script:Out 'department-reports/sales/copilot-usage-user-detail-d28.csv'
        $before = (Get-FileHash $file).Hash
        [void](& (Join-Path $script:Root 'scripts/Publish-DepartmentReports.ps1') -ConfigPath $script:ConfigFile -Apply -PrepareOnly)
        (Get-FileHash $file).Hash | Should -Be $before
    }
    It 'サマリーは、初回は比較なし、前回の記録があれば、伸びた部門を出す' {
        $first = & (Join-Path $script:Root 'scripts/New-DepartmentSummary.ps1') -ConfigPath $script:ConfigFile
        $first.ComparedWithPrevious | Should -BeFalse
        $first.Top.Count | Should -Be 3
        Test-Path $first.Summary | Should -BeTrue
        # 28 日前の記録を、少ないプロンプト数で作る
        $snapshot = Get-Content $first.Snapshot -Raw | ConvertFrom-Json
        foreach ($d in $snapshot.Departments) { $d.TotalPrompts = [int]([Math]::Max(10, [Math]::Floor($d.TotalPrompts / 2))) }
        $snapshot.RefreshDate = '2026-10-27'
        $snapshot | ConvertTo-Json -Depth 6 | Set-Content (Join-Path (Split-Path $first.Snapshot) 'department-stats-2026-10-27.json')
        $second = & (Join-Path $script:Root 'scripts/New-DepartmentSummary.ps1') -ConfigPath $script:ConfigFile
        $second.ComparedWithPrevious | Should -BeTrue
        $second.Surge.Count | Should -BeGreaterThan 0
        (Get-Content $second.Summary -Raw -Encoding UTF8) | Should -Match '前回から急に伸びた部門'
        # サーバー不要の単一 HTML も出力する（スクリプトと外部への通信を含まない）
        $html = Get-Content $second.Html -Raw -Encoding UTF8
        $html | Should -Match '前回から急に伸びた部門'
        $html | Should -Not -Match '<script|https?://|@'
    }
}

Describe 'Read-CsvTable' {
    It 'すべての値が引用符で囲まれた形式と、引用符のない形式を、BOM の有無によらず読む' {
        foreach ($text in "`"a`",`"b,c`",`"`"`r`n`"1`",`"2`",`"3`"`r`n", "a,b,c`n1,2,3`n", ([string][char]0xFEFF + "a,b,c`r`n1,2,3")) {
            $t = Read-CsvTable -Text $text
            $t.Headers.Count | Should -Be 3
            @($t.Rows).Count | Should -Be 1
            $t.Rows[0][2] | Should -Be '3'
        }
        (Read-CsvTable -Text "`"a`",`"b,c`",`"`"`r`n`"1`",`"2`",`"3`"").Headers[1] | Should -Be 'b,c'
        (Read-CsvTable -Text "`"a`",`"b`",`"c`"`r`n`"`",`"`",`"`"").Rows[0].Count | Should -Be 3
    }
    It '一部だけ引用符がある形式、値の中の引用符、途中の空行は、汎用のパーサーで正しく読む' {
        $t = Read-CsvTable -Text "h1,h2,h3`r`n1,`"a,b`",3`r`n`r`n4,`"x`"`"y`",6`r`n"
        @($t.Rows).Count | Should -Be 2
        $t.Rows[0][1] | Should -Be 'a,b'
        $t.Rows[1][1] | Should -Be 'x"y'
    }
}

Describe 'Import-ReportSourceTable（管理センターの生ファイル）' {
    It '余分な列があっても、D28 でも、BOM の有無や引用符の有無によらず、20 列として取り込む' {
        $dir = New-TempDirectory
        $cases = @(@{ Name = 'bom'; Bom = $true; Unquoted = $false }, @{ Name = 'nobom'; Bom = $false; Unquoted = $false }, @{ Name = 'unquoted'; Bom = $true; Unquoted = $true })
        foreach ($case in $cases) {
            $path = Join-Path $dir ("FastCopilotActivityUserDetail_$($case.Name).csv")
            Write-ManualCsv -Path $path -Bom:$case.Bom -Unquoted:$case.Unquoted
            $table = Import-ReportSourceTable -Path $path -Columns $script:Columns
            $table.Headers | Should -Be $script:Headers
            @($table.Rows).Count | Should -Be $script:Sample.Count
            $table.Rows[0][4] | Should -Be '28'
            $table.Rows[0][1] | Should -Be $script:Sample[0].'User Principal Name'
        }
    }
    It '28 日以外の期間は、停止する' {
        $dir = New-TempDirectory; $path = Join-Path $dir 'a.csv'
        Write-ManualCsv -Path $path
        (Get-Content $path -Raw -Encoding UTF8).Replace('"D28"', '"D7"') | Set-Content $path -Encoding UTF8
        { Import-ReportSourceTable -Path $path -Columns $script:Columns } | Should -Throw '*28*'
    }
}

Describe 'Read-DepartmentMaster' {
    It '列名の別名（UPN、メールアドレス、部門、所属）を使える' {
        $dir = New-TempDirectory
        "`"メールアドレス`",`"部門`"`r`n`"a@contoso.example`",`" 営業本部 `"" | Set-Content (Join-Path $dir 'a.csv') -Encoding UTF8
        "UPN,所属`r`nb@contoso.example,IT企画部" | Set-Content (Join-Path $dir 'b.csv') -Encoding UTF8
        (Read-DepartmentMaster -Path (Join-Path $dir 'a.csv')).Department | Should -Be @('営業本部')
        (Read-DepartmentMaster -Path (Join-Path $dir 'b.csv')).Department | Should -Be @('IT企画部')
    }
    It '列名が想定と違えば、正しい列名を示して停止する' {
        $dir = New-TempDirectory
        "mail,team,other`r`na,b,c" | Set-Content (Join-Path $dir 'c.csv') -Encoding UTF8
        { Read-DepartmentMaster -Path (Join-Path $dir 'c.csv') } | Should -Throw '*UserPrincipalName*Department*'
    }
}

Describe '部門名の表記と、突合の大文字小文字' {
    It '突合は大文字小文字を区別せず、出力の部門名と部門フォルダー名は、所属の一覧の表記（最初に出た表記）を保つ' {
        function New-Row([string]$Upn, [string]$Name) { $r = $script:Sample[0].PSObject.Copy(); $r.'User Principal Name' = $Upn; $r.'Display Name' = $Name; $r }
        $source = @((New-Row 'u1@contoso.example' 'Name 1'), (New-Row 'U2@Contoso.Example' 'Name 2'), (New-Row 'u3@contoso.example' 'Name 3'), (New-Row 'u4@contoso.example' 'Name 4'))
        $master = @(
            [pscustomobject]@{ UserPrincipalName = 'u1@contoso.example'; Department = 'DWP' },
            [pscustomobject]@{ UserPrincipalName = 'u2@contoso.example'; Department = 'dwp' },
            [pscustomobject]@{ UserPrincipalName = 'u3@contoso.example'; Department = 'IT企画部' },
            [pscustomobject]@{ UserPrincipalName = 'u4@contoso.example'; Department = 'it企画部' })
        $plan = Get-DepartmentPlan $source $master $script:PublicHeaders 'salt'
        @($plan.Departments.Keys | Sort-Object) | Should -Be @('DWP', 'IT企画部')
        $plan.Departments['DWP'].Count | Should -Be 2
        $plan.Departments['it企画部'].Count | Should -Be 2
        $plan.Departments['DWP'][0].Department | Should -BeExactly 'DWP'
        $plan.Departments['DWP'][1].Department | Should -BeExactly 'DWP'
    }
}

Describe 'Assert-PublicCsvText（誤検知と遮断）' {
    BeforeAll {
        $script:Valid = [Collections.Generic.HashSet[string]]::new([string[]]@('IT', 'DWP', 'IT企画部'), [StringComparer]::OrdinalIgnoreCase)
        function script:New-PublicLine([string]$Department, [string]$Id = 'abe0ba0ba0ca', [string]$Prompts = '28') {
            $cells = foreach ($h in $script:PublicHeaders) {
                if ($h -eq 'Department') { $Department } elseif ($h -eq 'Anonymous ID') { $Id }
                elseif ($h -eq 'Report Period') { '28' } elseif ($h -eq 'Prompts submitted for All Apps') { $Prompts }
                elseif ($h -like '*Date*' -or $h -like 'Last activity*') { '2026-12-14' } else { '5' }
            }
            ConvertTo-CsvLine -Cells ([string[]]$cells)
        }
        function script:Test-Public([string[]]$Lines, $Identifiers = $null, $ValidDepartments = $script:Valid) {
            Assert-PublicCsvText -Text (New-CsvText -Headers $script:PublicHeaders -Lines $Lines) -Headers $script:PublicHeaders -ExpectedRows $Lines.Count -Identifiers $Identifiers -ValidDepartments $ValidDepartments
        }
    }
    It 'ABE、BABA、CAFE、IT、28 という表示名や、部門名 IT があっても、誤検知しない' {
        $identifiers = [Collections.Generic.HashSet[string]]::new([string[]]@('ABE', 'BABA', 'CAFE', 'IT', '28', 'DEAD', 'FACE', 'a@contoso.example'), [StringComparer]::OrdinalIgnoreCase)
        { Test-Public @((New-PublicLine 'IT'), (New-PublicLine 'DWP' 'babaabe0cafe'), (New-PublicLine 'IT企画部' 'deadface0123')) $identifiers } | Should -Not -Throw
    }
    It '本物の表示名、UPN、列の欠落、型の違いは、確実に遮断する' {
        $identifiers = [Collections.Generic.HashSet[string]]::new([string[]]@('Taro Yamada'), [StringComparer]::OrdinalIgnoreCase)
        { Test-Public @((New-PublicLine 'Taro Yamada')) $identifiers } | Should -Throw
        { Test-Public @((New-PublicLine 'Taro Yamada')) $identifiers $null } | Should -Throw '*表示名*'
        { Test-Public @((New-PublicLine 'IT').Replace('"IT"', '"a@contoso.example"')) $null $null } | Should -Throw '*@*'
        { Test-Public @((New-PublicLine 'IT' 'ABCDEF123456')) } | Should -Throw
        { Test-Public @((New-PublicLine 'IT' 'not-a-hex-id')) } | Should -Throw
        { Test-Public @((New-PublicLine 'IT' 'abe0ba0ba0ca' 'many')) } | Should -Throw
        { Test-Public @((New-PublicLine 'Unknown')) } | Should -Throw
        { Assert-PublicCsvText -Text ((New-CsvText -Headers $script:PublicHeaders -Lines @((New-PublicLine 'IT'))) -replace '"Department",', '') -Headers $script:PublicHeaders } | Should -Throw
        { Assert-PublicCsvText -Text (New-CsvText -Headers $script:PublicHeaders -Lines @((New-PublicLine 'IT'))) -Headers $script:PublicHeaders -ExpectedRows 2 } | Should -Throw '*行数*'
    }
}

Describe 'モードの自動判定' {
    It 'publishMode の auto は、同期フォルダー、siteUrl、どちらもなし（prepareOnly）の順で決める' {
        function Get-Mode([string]$Site, [string]$Local, [string]$Override) {
            $config = [pscustomobject]@{ PublishMode = 'auto'; LocalPublishDirectory = $Local; SiteUrl = $Site }
            if ($Override) { Resolve-PublishMode -Config $config -Override $Override } else { Resolve-PublishMode -Config $config }
        }
        Get-Mode '' '' | Should -Be 'prepareOnly'
        Get-Mode 'https://contoso.sharepoint.com/sites/x' '' | Should -Be 'prepareOnly'
        Get-Mode 'https://fabrikam.sharepoint.com/sites/x' '' | Should -Be 'graph'
        Get-Mode 'https://fabrikam.sharepoint.com/sites/x' 'D:\sync' | Should -Be 'localFolder'
        Get-Mode '' 'D:\sync' 'graph' | Should -Be 'graph'
    }
    It 'sourceMode の auto は、input に CSV があれば localCsv（最新のファイル）、なければ graph' {
        $dir = New-TempDirectory
        $config = [pscustomobject]@{ SourceMode = 'auto'; InputDirectory = $dir; DataDirectory = (Join-Path $dir 'out') }
        (Resolve-SourceMode -Config $config).Mode | Should -Be 'graph'
        { Resolve-SourceMode -Config $config -Override localCsv } | Should -Throw '*input*'
        'a' | Set-Content (Join-Path $dir 'old.csv'); (Get-Item (Join-Path $dir 'old.csv')).LastWriteTimeUtc = [datetime]'2026-01-01'
        'b' | Set-Content (Join-Path $dir 'FastCopilotActivityUserDetail_new.csv')
        $resolved = Resolve-SourceMode -Config $config
        $resolved.Mode | Should -Be 'localCsv'
        Split-Path -Leaf $resolved.InputPath | Should -Be 'FastCopilotActivityUserDetail_new.csv'
    }
}

Describe 'Connect-ReportGraph の WAM 無効化と再サインイン' {
    It 'disableWam が有効なら WAM を無効にし、-DisconnectFirst なら、先に既存の接続を切る' {
        Mock Set-MgGraphOption { } -ModuleName Common
        Mock Disconnect-MgGraph { } -ModuleName Common
        Mock Connect-MgGraph { } -ModuleName Common
        Mock Get-MgContext { [pscustomobject]@{ TenantId = 't'; Scopes = @('Reports.Read.All') } } -ModuleName Common
        [void](Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = ''; DisableWam = $true }) -Scopes @('Reports.Read.All') -DisconnectFirst)
        Should -Invoke Set-MgGraphOption -ModuleName Common -Times 1 -Exactly
        Should -Invoke Disconnect-MgGraph -ModuleName Common -Times 1 -Exactly
        [void](Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = ''; DisableWam = $false }) -Scopes @('Reports.Read.All'))
        Should -Invoke Set-MgGraphOption -ModuleName Common -Times 1 -Exactly
        Should -Invoke Disconnect-MgGraph -ModuleName Common -Times 1 -Exactly
    }
}

Describe 'localFolder 配置（Graph に接続しない）' -Skip:(-not $IsWindows) {
    It '2 回実行しても、ファイルは増えず、内容（ハッシュ）が同じで、Graph への接続は 0 回' {
        Mock Connect-MgGraph { throw 'Graph に接続しました' } -ModuleName Common
        Mock Invoke-MgGraphRequest { throw 'Graph を呼び出しました' } -ModuleName Common
        $ws = New-ScriptWorkspace
        $publish = Join-Path $script:Root 'scripts/Publish-DepartmentReports.ps1'
        $first = & $publish -ConfigPath $ws.Config -Apply
        $first.State | Should -Be 'Published'
        $first.PublishMode | Should -Be 'localFolder'
        $first.SourceMode | Should -Be 'localCsv'
        $files = @(Get-ChildItem $ws.Publish -Recurse -File -Force)
        $files.Count | Should -Be 5
        @($first.Uploads | Where-Object Replaced).Count | Should -Be 0
        $hashes = ($files | Sort-Object FullName | ForEach-Object { (Get-FileHash $_.FullName).Hash }) -join ','
        $second = & $publish -ConfigPath $ws.Config -Apply
        @($second.Uploads | Where-Object Replaced).Count | Should -Be 5
        $after = @(Get-ChildItem $ws.Publish -Recurse -File -Force)
        $after.Count | Should -Be 5
        (($after | Sort-Object FullName | ForEach-Object { (Get-FileHash $_.FullName).Hash }) -join ',') | Should -Be $hashes
        @($after | Where-Object Name -like '.write-*').Count | Should -Be 0
        $text = ($after | ForEach-Object { Get-Content $_.FullName -Raw -Encoding UTF8 }) -join ''
        $text | Should -Not -Match '@|Sample User'
        Should -Not -Invoke Connect-MgGraph -ModuleName Common
        Should -Not -Invoke Invoke-MgGraphRequest -ModuleName Common
    }
    It '配置先が見つからない、または隔離フォルダーなら、停止する' {
        $ws = New-ScriptWorkspace -PublishDirectory (Join-Path ([IO.Path]::GetTempPath()) 'crs-missing-folder')
        $publish = Join-Path $script:Root 'scripts/Publish-DepartmentReports.ps1'
        { & $publish -ConfigPath $ws.Config -Apply } | Should -Throw '*localPublishDirectory*'
        $ws2 = New-ScriptWorkspace -PublishDirectory (Join-Path (Join-Path (New-TempDirectory) 'x') 'y')
        $config = Get-Content $ws2.Config -Raw | ConvertFrom-Json
        $quarantine = Join-Path $config.dataDirectory 'quarantine'
        [void](New-Item -ItemType Directory -Path $quarantine -Force)
        $config.localPublishDirectory = $quarantine
        $config | ConvertTo-Json | Set-Content $ws2.Config
        { & $publish -ConfigPath $ws2.Config -Apply } | Should -Throw '*隔離*'
    }
}

Describe 'Invoke-ReportPipeline（一気通貫）' -Skip:(-not $IsWindows) {
    It 'dry-run は配置せず、-Apply は 4 ステップを通して、個人情報を含まない実行結果とサマリー（Markdown と単一 HTML）を出す' {
        Mock Connect-MgGraph { throw 'Graph に接続しました' } -ModuleName Common
        $ws = New-ScriptWorkspace
        $pipeline = Join-Path $script:Root 'scripts/Invoke-ReportPipeline.ps1'
        $dry = & $pipeline -ConfigPath $ws.Config 6>$null
        $dry.State | Should -Be 'DryRun'
        $dry.Plan | Should -Be 'D'
        $dry.CountsMatch | Should -BeTrue
        @(Get-ChildItem $ws.Publish -Recurse -File).Count | Should -Be 0
        Test-Path (Join-Path $ws.Out 'department-reports') | Should -BeFalse
        $run = & $pipeline -ConfigPath $ws.Config -Apply 6>$null
        $run.State | Should -Be 'Succeeded'
        $run.InputFile | Should -Be 'FastCopilotActivityUserDetail_20261215.csv'
        ($run.PublicRows + $run.QuarantineCount) | Should -Be $run.InputRows
        $run.InputRows | Should -Be $script:Sample.Count
        @($run.Top).Count | Should -Be 3
        @($run.Steps | Where-Object Status -eq 'done').Count | Should -Be 4
        $summary = Join-Path $ws.Out 'summary'
        $record = Get-Content (Join-Path $summary 'latest-run.json') -Raw -Encoding UTF8
        $record | Should -Not -Match '@|Sample User'
        (Get-Content (Join-Path $summary 'latest-summary.html') -Raw -Encoding UTF8) | Should -Not -Match '<script|https?://'
        @(Get-ChildItem $ws.Publish -Recurse -File).Count | Should -Be 5
        Should -Not -Invoke Connect-MgGraph -ModuleName Common
    }
    It '失敗しても、実行結果に失敗したステップを残す（個人情報は含めない）' {
        $ws = New-ScriptWorkspace
        $config = Get-Content $ws.Config -Raw | ConvertFrom-Json
        $config.masterPath = Join-Path $ws.Work 'missing-master.csv'
        $config | ConvertTo-Json | Set-Content $ws.Config
        { & (Join-Path $script:Root 'scripts/Invoke-ReportPipeline.ps1') -ConfigPath $ws.Config -Apply 6>$null } | Should -Throw
        $record = Get-Content (Join-Path $ws.Out 'summary/latest-run.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        $record.State | Should -Be 'Failed'
        $record.FailedStep | Should -Be 'Step 2'
    }
    It 'config.json がまだ無い初回状態でも、事前準備の案内を latest-run.json に残す' {
        $emptyDir = New-TempDirectory
        $missingConfig = Join-Path $emptyDir 'config.json'
        { & (Join-Path $script:Root 'scripts/Invoke-ReportPipeline.ps1') -ConfigPath $missingConfig 6>$null } | Should -Throw '*config.sample.json*'
        $record = Get-Content (Join-Path $emptyDir 'output/summary/latest-run.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        $record.State | Should -Be 'Failed'
        $record.FailedStep | Should -Be '事前準備'
        $record.ErrorMessage | Should -Match 'config\.sample\.json'
    }
    It 'Test-ReportEnvironment.ps1 は config.json が未作成でもエラーにならず環境診断を返す' {
        $missing = Join-Path (New-TempDirectory) 'config.json'
        $diag = & (Join-Path $script:Root 'scripts/Test-ReportEnvironment.ps1') -ConfigPath $missing 6>$null
        $diag.GraphChecked | Should -BeFalse
        @($diag.Checks | Where-Object Name -eq 'config.json')[0].Status | Should -Be 'Info'
    }
}

Describe 'Windows PowerShell 5.1 / PowerShell 7 互換ゲート' {
    It 'すべての .ps1 / .psm1 が UTF-8（BOM 付き）で保存されており、構文エラーが 0 件である' {
        $psFiles = @(Get-ChildItem -LiteralPath $script:Root -Recurse -File | Where-Object { $_.Extension -in @('.ps1', '.psm1') })
        $psFiles.Count | Should -BeGreaterOrEqual 8
        foreach ($file in $psFiles) {
            $bytes = [IO.File]::ReadAllBytes($file.FullName)
            ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) | Should -BeTrue -Because "$($file.Name) に UTF-8 BOM が必要です"
            $tokens = $null
            $errors = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
            $errors.Count | Should -Be 0 -Because "$($file.Name) に構文エラーがあってはなりません"
        }
    }
    It 'ConvertFrom-JsonToHashtable と Get-Sha256Hex と Move-VerifiedFile が期待どおり動く' {
        $h = ConvertFrom-JsonToHashtable -Text '{"@odata.nextLink":"https://graph.microsoft.com/v1.0/x","value":[{"id":"1","name":"営業部","folder":{}}]}'
        $h | Should -BeOfType [hashtable]
        $h['@odata.nextLink'] | Should -Be 'https://graph.microsoft.com/v1.0/x'
        @($h['value']).Count | Should -Be 1
        $h['value'][0].ContainsKey('folder') | Should -BeTrue
        (Get-Sha256Hex -Bytes ([Text.Encoding]::UTF8.GetBytes('abc'))).Length | Should -Be 64
        $dir = New-TempDirectory
        $src = Join-Path $dir 'a.tmp'
        $dst = Join-Path $dir 'b.txt'
        [IO.File]::WriteAllText($src, 'v1', [Text.UTF8Encoding]::new($false))
        Move-VerifiedFile -Source $src -Destination $dst
        [IO.File]::ReadAllText($dst) | Should -Be 'v1'
        [IO.File]::WriteAllText($src, 'v2', [Text.UTF8Encoding]::new($false))
        Move-VerifiedFile -Source $src -Destination $dst -Overwrite
        [IO.File]::ReadAllText($dst) | Should -Be 'v2'
    }
}

Describe 'Get-DepartmentMaster（Graph からのライセンス集計・所属一覧一括取得）' -Skip:(-not $IsWindows) {
    It '1 人ずつの API 呼び出しを行わずページング一括取得で所属一覧とライセンス集計を作成し、サマリー HTML にも反映する' {
        $ws = New-ScriptWorkspace
        $masterOut = Join-Path $ws.Work 'graph-master.csv'
        $cfg = Get-Content -LiteralPath $ws.Config -Raw -Encoding UTF8 | ConvertFrom-Json
        $cfg | Add-Member -NotePropertyName masterPath -NotePropertyValue $masterOut -Force
        $cfg | Add-Member -NotePropertyName masterSourceMode -NotePropertyValue 'graph' -Force
        $cfg | Add-Member -NotePropertyName emptyDepartmentLabel -NotePropertyValue '未設定' -Force
        [IO.File]::WriteAllText($ws.Config, ($cfg | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))

        Mock Connect-MgGraph { } -ModuleName Common
        Mock Get-MgContext { [pscustomobject]@{ TenantId = 't'; Scopes = @('Directory.Read.All') } } -ModuleName Common
        Mock Invoke-MgGraphRequest {
            $bodyText = if ($Uri -match '/subscribedSkus') {
                '{"value":[{"skuId":"6fd2c87f-b296-42f0-b197-1e91e994b900","skuPartNumber":"Microsoft_365_Copilot","capabilityStatus":"Enabled","consumedUnits":8,"prepaidUnits":{"enabled":10,"suspended":0,"warning":0}}]}'
            } elseif ($Uri -match 'page=2') {
                '{"value":[{"userPrincipalName":"user04@contoso.example","department":"Sales"},{"userPrincipalName":"user05@contoso.example","department":"Engineering"},{"userPrincipalName":"user06@contoso.example","department":"Engineering"},{"userPrincipalName":"user07@contoso.example","department":""}]}'
            } else {
                '{"@odata.nextLink":"https://graph.microsoft.com/v1.0/users?page=2","value":[{"userPrincipalName":"user01@contoso.example","department":"Sales"},{"userPrincipalName":"user02@contoso.example","department":"Sales"},{"userPrincipalName":"user03@contoso.example","department":"Sales"}]}'
            }
            $resp = [Net.Http.HttpResponseMessage]::new([Net.HttpStatusCode]::OK)
            $resp.Content = [Net.Http.StringContent]::new($bodyText, [Text.Encoding]::UTF8, 'application/json')
            return $resp
        } -ModuleName Common

        $pipeline = Join-Path $script:Root 'scripts/Invoke-ReportPipeline.ps1'
        $run = & $pipeline -ConfigPath $ws.Config -Apply -UseExistingConsent 6>$null
        $run.State | Should -Be 'Succeeded'
        $run.CountsMatch | Should -BeTrue
        $run.PublicRows | Should -Be 7
        Should -Invoke Invoke-MgGraphRequest -ModuleName Common -Times 3 -Exactly
        $licJson = Get-Content -LiteralPath (Join-Path $ws.Out 'summary/license-summary.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        $licJson.Skus[0].EnabledUnits | Should -Be 10
        $licJson.Skus[0].ConsumedUnits | Should -Be 8
        $licJson.Skus[0].AvailableUnits | Should -Be 2
        $licJson.Skus[0].AssignmentRatePercent | Should -Be 80
        $html = Get-Content -LiteralPath (Join-Path $ws.Out 'summary/latest-summary.html') -Raw -Encoding UTF8
        $html | Should -Match 'ライセンスの割り当て状況'
        $html | Should -Match 'Microsoft_365_Copilot'
    }
}

Describe 'アカウント自動選択・自動切り替え（.env / 環境変数 + LoginHint）' {
    It '.env から用途別アカウントを読み取り、一致時は再サインイン省略・不一致時は自動 Disconnect して LoginHint を渡す' {
        $dir = New-TempDirectory
        $cfgPath = Join-Path $dir 'config.json'
        '{}' | Set-Content -LiteralPath $cfgPath -Encoding UTF8
        [IO.File]::WriteAllText((Join-Path $dir '.env'), "COPILOT_MASTER_ACCOUNT=user01@contoso.example`r`nCOPILOT_REPORT_ACCOUNT=admin01@contoso.example`r`n", [Text.UTF8Encoding]::new($false))

        Get-ConfiguredAccountHint -Purpose 'Master' -ConfigPath $cfgPath | Should -Be 'user01@contoso.example'
        Get-ConfiguredAccountHint -Purpose 'Report' -ConfigPath $cfgPath | Should -Be 'admin01@contoso.example'
        Get-ConfiguredAccountHint -Purpose 'Publish' -ConfigPath $cfgPath | Should -Be ''

        # (1) 既に同じアカウント＆スコープで接続中なら Connect-MgGraph を呼ばずスキップする
        Mock Connect-MgGraph { param($Scopes, $LoginHint, [switch]$NoWelcome) } -ModuleName Common
        Mock Disconnect-MgGraph { } -ModuleName Common
        Mock Set-MgGraphOption { param([bool]$DisableLoginByWAM) } -ModuleName Common
        Mock Get-MgContext { [pscustomobject]@{ Account = 'admin01@contoso.example'; TenantId = ''; Scopes = @('Reports.Read.All') } } -ModuleName Common

        $ctx1 = Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = ''; DisableWam = $true }) -Scopes @('Reports.Read.All') -AccountHint 'admin01@contoso.example'
        $ctx1.Account | Should -Be 'admin01@contoso.example'
        Should -Not -Invoke Connect-MgGraph -ModuleName Common
        Should -Not -Invoke Disconnect-MgGraph -ModuleName Common

        # (2) 別のアカウント（user01）で接続中に admin01 を要求したら、自動で Disconnect してから Connect する
        $global:MockCurrentAccount = 'user01@contoso.example'
        try {
            Mock Get-MgContext { [pscustomobject]@{ Account = $global:MockCurrentAccount; TenantId = ''; Scopes = @('Reports.Read.All') } } -ModuleName Common
            Mock Connect-MgGraph { param($Scopes, $LoginHint, [switch]$NoWelcome) $global:MockCurrentAccount = 'admin01@contoso.example' } -ModuleName Common

            $ctx2 = Connect-ReportGraph -Config ([pscustomobject]@{ TenantId = ''; DisableWam = $true }) -Scopes @('Reports.Read.All') -AccountHint 'admin01@contoso.example'
            $ctx2.Account | Should -Be 'admin01@contoso.example'
            Should -Invoke Disconnect-MgGraph -ModuleName Common -Times 1 -Exactly
            Should -Invoke Connect-MgGraph -ModuleName Common -Times 1 -Exactly
        } finally {
            Remove-Variable -Name MockCurrentAccount -Scope Global -ErrorAction SilentlyContinue
        }
    }

    It '部門名に / や : が含まれていても、CSV 内の正式名を保ったまま安全なフォルダー名（衝突回避つき）へ出力しサマリーも通る' {
        $ws = New-ScriptWorkspace
        $slashMaster = Join-Path $ws.Work 'slash-master.csv'
        $masterLines = @(
            '"UserPrincipalName","Department"',
            '"user01@contoso.example","M365/DWP推進部"',
            '"user02@contoso.example","M365/DWP推進部"',
            '"user03@contoso.example","M365/DWP推進部"',
            '"user04@contoso.example","M365_DWP推進部"',
            '"user05@contoso.example","営業:第一/第二"',
            '"user06@contoso.example","営業:第一/第二"',
            '"user07@contoso.example","営業:第一/第二"'
        )
        [IO.File]::WriteAllText($slashMaster, (($masterLines -join "`r`n") + "`r`n"), [Text.UTF8Encoding]::new($true))
        $cfg = Get-Content -LiteralPath $ws.Config -Raw -Encoding UTF8 | ConvertFrom-Json
        $cfg.masterPath = $slashMaster
        [IO.File]::WriteAllText($ws.Config, ($cfg | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))

        $run = & (Join-Path $script:Root 'scripts/Invoke-ReportPipeline.ps1') -ConfigPath $ws.Config -Apply 6>$null
        $run.State | Should -Be 'Succeeded'
        $run.PublicRows | Should -Be 7
        $pubFolders = @(Get-ChildItem -LiteralPath $ws.Publish -Directory)
        $pubFolders.Count | Should -Be 3
        $html = Get-Content -LiteralPath (Join-Path $ws.Out 'summary/latest-summary.html') -Raw -Encoding UTF8
        $html | Should -Match 'M365/DWP推進部'
        $html | Should -Match '営業:第一/第二'
    }
}



