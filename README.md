# Copilot 利用状況レポートの自動化（サンプル）

Microsoft 365 Copilot の利用状況レポートを、Microsoft Graph から取得し、所属を付けて部門別の CSV にして、SharePoint に配置するサンプルです。PowerShell で、実行者本人のサインインで動きます。GitHub Copilot に指示して、自分の環境に合わせて直すことを想定しています。

```
1 取得  →  2 所属付加・部門別出力  →  3 配置（SharePoint）  →  4 サマリー（上位 3・急に伸びた部門）
```

| 工程 | スクリプト | 内容 |
| --- | --- | --- |
| 1 | `scripts/Get-CopilotReport.ps1` | 直近 28 日のレポート（Graph v1.0）を取得し、現行の管理センターの CSV と同じ 20 列・列順で保存する |
| 2・3 | `scripts/Publish-DepartmentReports.ps1` | 所属の一覧（UPN と部門）と突合し、部門別の公開用 CSV と、隔離 CSV を作る。公開前の検査を通ったものだけを、SharePoint に配置する |
| 4 | `scripts/New-DepartmentSummary.ps1` | 部門別の CSV から、利用部門の上位 3 と、前回から急に伸びた部門の、簡易なサマリーを作る |

毎回同じ結果になる処理は、スクリプトが行います。GitHub Copilot には、指示の受付、スクリプトの修正、エラーの調査、サマリーの所見の作成を任せます。

## 前提

- Windows、PowerShell 7.2 以上（匿名 ID の塩の保護に、Windows の DPAPI を使います）
- Microsoft Graph PowerShell SDK（`Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`）
- テスト用に、Pester 5.5 以上
- 権限: 管理者の同意と、実行者のロールが必要です。[docs/permissions.md](docs/permissions.md) を参照してください。

## 当日の進め方

1. 手順 0（最短確認）で、取得できることを確かめます。
2. 「実際の環境で使う」の手順 1〜6 を、順に進めます。
3. GitHub Copilot への頼み方の例は、[docs/copilot-prompts.md](docs/copilot-prompts.md) にあります。そのまま使う必要はなく、言い換えて構いません。ライセンス数の取得（任意）の例も含みます。

Copilot のチャットに読み込ませる情報（UPN、表示名、所属の一覧など）の範囲は、組織の方針に合わせて決めてください。

## 手順 0: 最短確認（実行者本人のアカウントで）

実際にレポートを取得する方の PowerShell 7 で、次を実行します。最後の行が `200` なら、管理者の同意、実行者のロール、サインインの制限は足りています。管理者のアカウントでは、確認になりません。

```powershell
Connect-MgGraph -Scopes "Reports.Read.All"
$base = "https://graph.microsoft.com/v1.0/copilot/reports"
$uri = "$base/getMicrosoft365CopilotUsageUserDetail(period='D28')"
$r = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType HttpResponseMessage
[int]$r.StatusCode
```

| 結果 | 意味 |
| --- | --- |
| 200 | 問題なし。匿名化の設定、配置先の書き込み、所属の一覧は、別に確認します |
| 「管理者の承認が必要」 | アプリへの管理者の同意がありません |
| 403 | 実行者に、レポートを読めるロールがありません |
| サインインが止まる | 条件付きアクセスなどの制限の可能性があります |
| 502 | 一時的な失敗です。数秒おいて、もう一度実行します |

詳細は、[docs/permissions.md](docs/permissions.md) を参照してください。

## まず試す（サインインなし・架空のデータ）

サインインも Graph の呼び出しもせず、同梱の架空のデータで、工程 2 と 4 を試せます。

```powershell
Copy-Item config.sample.json config.json
New-Item -ItemType Directory output | Out-Null
Copy-Item data/sample-export.csv output/copilot-usage-user-detail-d28.csv
Copy-Item data/dept-master.sample.csv data/dept-master.csv

.\scripts\Publish-DepartmentReports.ps1                    # 検査だけ（ファイルは作らない）
.\scripts\Publish-DepartmentReports.ps1 -Apply -PrepareOnly # output/department-reports と output/quarantine を作る
.\scripts\New-DepartmentSummary.ps1                        # output/summary にサマリーを作る
```

自動テストは、次のとおりです（架空のデータだけを使います）。

```powershell
Invoke-Pester ./tests
```

## 実際の環境で使う

1. `config.sample.json` を `config.json` にコピーして、値を書き換えます。

   | 項目 | 内容 |
   | --- | --- |
   | `tenantId` | テナント ID。省略すると、サインインしたテナントを使う |
   | `siteUrl` | 配置先の SharePoint サイトの URL（例: `https://<テナント>.sharepoint.com/sites/<サイト>`） |
   | `uploadScopes` | 配置に使うスコープ。既定は `["Sites.Selected"]`（[docs/permissions.md](docs/permissions.md)） |
   | `dataDirectory` | 保存先。既定は `./output` |
   | `masterPath` | 所属の一覧。既定は `./data/dept-master.csv` |
   | `minUsers` | 利用者がこの人数に満たない部門は、サマリーの順位と比較から除く。既定は 3 |

2. 所属の一覧 `data/dept-master.csv` を用意します（`data/dept-master.sample.csv` を参考に、列は `UserPrincipalName` と `Department` の 2 つ）。整った形でなくてよく、GitHub Copilot に作らせることもできます。

3. レポートを取得します。

   ```powershell
   .\scripts\Get-CopilotReport.ps1            # 列対応表の確認だけ
   .\scripts\Get-CopilotReport.ps1 -Apply     # ブラウザーでサインインし、取得して保存
   ```

   保存先は `output/copilot-usage-user-detail-d28.csv` です。既存のファイルは、`-Force` を付けない限り、上書きしません。

4. 部門別に分けて、ローカルで検査します。

   ```powershell
   .\scripts\Publish-DepartmentReports.ps1 -Apply -PrepareOnly
   ```

   `output/quarantine` の隔離 CSV で、所属が見つからなかった人などを確認します。

5. SharePoint に配置します。

   ```powershell
   .\scripts\Publish-DepartmentReports.ps1 -Apply
   ```

   固定のファイル名で、既存のファイルに上書きするので、同じ入力で再実行しても、ファイル数は増えません。配置のあと、内容を読み戻して、一致を確認します。

6. サマリーを作ります。

   ```powershell
   .\scripts\New-DepartmentSummary.ps1
   ```

   実行のたびに、集計の記録（`department-stats-<日付>.json`）を残します。次回の実行で、直前の記録と比べて、プロンプト数が伸びた部門を出します。28 日より短い間隔で実行すると、集計の範囲が重なり、差は小さく出ます。

## 部門別の CSV の仕様

- 公開用 CSV は、現行の 20 列から、`User Principal Name` と `Display Name` を外し、`Department`（部門名。小文字に統一）と `Anonymous ID` を加えた 20 列です。
- `Anonymous ID` は、正規化した UPN と固定の塩を連結した SHA-256 の先頭 12 文字です。塩は、最初の実行で作り、`output/quarantine/anonymous-id-salt.bin` に、実行した OS ユーザーだけが復号できる形で保存します。削除すると、ID が変わります。これは仮名化で、再識別を完全に防ぐものではありません。
- 次の人は、公開せず、隔離します。UPN が空、所属の一覧にない、部門が空、部門が食い違う、レポート内で UPN が重複している。
- 配置の前に、次を検査し、1 件でも不合格なら、配置を始めません。列名と列順が許可リストと一致する、どのセルにも `@` がない、元の表示名と UPN が文字列として残っていない。
- 隔離 CSV には、元の個人情報が含まれます。`output/quarantine` を、共有・アップロードしないでください。
- 共有の設定は、変更しません。

## サマリーの所見を GitHub Copilot に作らせる

`New-DepartmentSummary.ps1` が作る表は、部門ごとの集計で、個人の情報を含みません。所見の文章は、この表を GitHub Copilot に渡して作ります。出力は、毎回変わりうるため、確認してから使ってください。

```text
output/summary の最新の department-summary-*.md を読んで、次の形で所見を作ってください。
- 利用部門の上位 3 と、その特徴（1 人あたりのプロンプト数、利用のあった人数の割合）を、各 1〜2 文で
- 前回から急に伸びた部門があれば、その部門と考えられる理由の候補（推測と分かるように）
- 数値は、表のとおりに書き、表にない数値や個人の情報は、書かないこと
```

## 動作確認の状況

- 架空のデータでの自動テスト（Pester 6.2.0）: 通過（Pester 5.5 は未確認）
- 検証用の Microsoft Entra テナントで、取得、部門別出力、SharePoint への配置（`Sites.Selected` と `Files.ReadWrite.All` の両方）、再実行での冪等性、サマリーを確認しました（各 1 回の観測。サインインはデバイスコード方式）。
- 未確認: 通常のブラウザー方式のサインイン、502 の再試行の実動作、利用者の環境（権限、条件付きアクセス、匿名化の設定、同意のポリシー）。利用の前に、[docs/permissions.md](docs/permissions.md) の確認を行ってください。
- 既知の注意:
  - デバイスコード方式では、`tenantId` を指定すると、最初の Graph 呼び出しが失敗する場合がありました（`tenantId` を外すと成功）。通常のブラウザー方式では未確認です。
  - 共通アプリに `Files.ReadWrite.All` の同意が残っていると、`uploadScopes` を `Sites.Selected` にしても、トークンに両方の権限が付き、`Sites.Selected` の範囲の制限が効きません（[docs/permissions.md](docs/permissions.md)）。

## トラブルシュート

| 症状 | 原因と対処 |
| --- | --- |
| サインインで「管理者の承認が必要」（スクリプトは、しばらく待って「サインインに失敗しました」で停止） | アプリへの管理者の同意がありません。[docs/permissions.md](docs/permissions.md) の「管理者が同意する方法」を参照 |
| 取得が HTTP 403 | 実行者に、レポートを読めるロールがありません（グローバル閲覧者だけでは、ユーザー別の詳細は取得できません） |
| 取得が HTTP 502 | 一時的な失敗です。スクリプトは、最大 5 回まで自動で再試行します |
| 「UPN が実名ではありません」の警告 | レポートの匿名化が有効です。無効にしないと、所属と突合できません |
| サイトを取得できない | `siteUrl` が正しいか、配置先のサイトに、アプリと実行者の権限があるかを確認します |
| 公開前の検査で停止する | 公開用の CSV に、個人情報が残っています。入力のデータと所属の一覧を確認します |

## ライセンス

[MIT](LICENSE)。このサンプルは、現状のまま提供されます。利用の前に、自分の環境で、内容と権限を確認してください。
