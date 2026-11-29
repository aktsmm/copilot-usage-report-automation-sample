#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.5.0' }
# 架空のデータだけを使う。サインイン、Graph の呼び出し、実データの読み取りはしない。
BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'scripts/Common.psm1') -Force
    foreach ($name in 'Invoke-MgGraphRequest', 'Connect-MgGraph', 'Get-MgContext') {
        if (-not (Get-Command $name -ErrorAction SilentlyContinue)) { Set-Item -Path "function:global:$name" -Value { } }
    }
    $script:Columns = Get-ExportColumns
    $script:Headers = @($script:Columns.name)
    $script:PublicHeaders = @($script:Headers | Where-Object { $_ -cnotin @('Display Name', 'User Principal Name') }) + @('Department', 'Anonymous ID')
    $script:Sample = @(Read-ReportCsv (Join-Path $script:Root 'data/sample-export.csv') $script:Headers)
    $script:Master = @(Read-ReportCsv (Join-Path $script:Root 'data/dept-master.sample.csv') @('UserPrincipalName', 'Department'))
    function script:New-TempDirectory { $p = Join-Path ([IO.Path]::GetTempPath()) ('crs-' + [guid]::NewGuid().ToString('N')); [void](New-Item -ItemType Directory -Path $p); $p }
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
        $config.UploadScopes | Should -Be @('Sites.Selected')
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
    It '部門名は小文字に統一され、部門ごとの人数が正しい' {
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
        (@{ dataDirectory = $out; masterPath = (Join-Path $script:Root 'data/dept-master.sample.csv'); minUsers = 3 } | ConvertTo-Json) | Set-Content $config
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
        (@{ dataDirectory = $out; masterPath = (Join-Path $script:Root 'data/dept-master.sample.csv'); minUsers = 3 } | ConvertTo-Json) | Set-Content $script:ConfigFile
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
    }
}
