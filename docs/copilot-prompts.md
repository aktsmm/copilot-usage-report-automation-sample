# GitHub Copilot への頼み方の例

当日の流れに沿った、頼み方の例です。**そのまま使う必要はなく、言い換えて構いません。** 環境（ファイルの場所、サイトの URL、所属の一覧の形式）に合わせて、置き換えてください。GitHub Copilot のチャットは、VS Code でこのフォルダーを開いて使います。ターミナルでコマンドを実行できる機能（エージェント）があると、実行まで任せられます。

Copilot のチャットに読み込ませる情報（UPN、表示名、所属の一覧など）の範囲は、組織の方針に合わせて決めてください。

出力は毎回変わることがあります。数値や件数は、スクリプトの出力で確認してください。

## はじめて試すとき（サインイン不要のサンプル体験）

> サンプルデータで試して。何ができたかと、サマリーの見方をやさしく教えて。

- 期待する結果: サインインなしで架空データの部門別分割とサマリー作成まで動き、`output/summary/latest-summary.html` ができる（既存のファイルがある場合は上書きしません）。

## 0. 事前の権限チェック（確認①・確認②）

> `Test-ReportEnvironment.ps1 -CheckGraph`（または README の「手順 0」の確認①・確認②）を実行したいので、どのアカウントでサインインすればいいか案内してから実行して。結果の意味と、使えるプラン（A〜D）を教えて。

- 期待する結果: 確認①が 200、確認②が True ならプラン A（全工程自動）。どちらかが NG でも、手動 CSV や PC 同期フォルダーを使うプラン B・C・D でそのまま進められます（[docs/permissions.md](permissions.md)）。

## 0.5 診断と一気通貫

> `Test-ReportEnvironment.ps1` を実行して、結果を説明して。`-CheckGraph` を付けるときは、先に、ブラウザーのサインインが開くことを教えて。使えるプラン（A〜D）と、次にやることを教えて。

> `Invoke-ReportPipeline.ps1` を、まず -Apply なしで実行して、件数と部門別の内訳を教えて。私が OK と言ったら、-Apply で本実行して、`output/summary` の最新のサマリーを読んで、所見を作って。

- 期待する結果: `output/summary/latest-run.json`（個人情報を含まない実行結果）と、サマリーの Markdown・HTML。総件数＝公開＋隔離。
- 「新しい CSV 入れたよ」と頼むだけでも、`.github/copilot-instructions.md` に従って、同じ処理を実行します。個人の行（UPN・氏名）は、チャットに出しません。

## 1. 全体の理解

> README と docs を読んで、このリポジトリの処理の流れと、実行する前に確認することを、5 行で説明して。

## 2. 設定

> config.sample.json から config.json を作って。siteUrl は `https://<テナント>.sharepoint.com/sites/<サイト>`、uploadScopes は `["Files.ReadWrite.All"]` のまま。tenantId は空のままにして。同期フォルダーに配置する場合は、siteUrl は空にして、localPublishDirectory に `<同期フォルダーのパス>` を設定して。

- 期待する結果: `config.json` ができる（リポジトリの管理対象外）。
- うまくいかないとき: `uploadScopes` の違いは、[docs/permissions.md](permissions.md) の「配置用のスコープ」を参照してください。

## 3. 所属の一覧

> 手元の `<ファイルの形式や場所>` から、`UserPrincipalName` と `Department` の 2 列の `data/dept-master.csv` を作って。形式が整っていない部分は、直す方針を教えて。

- 期待する結果: 2 列の CSV。整った形でなくても、サンプルの `data/dept-master.sample.csv` と同じ列名にします。

## 4. 取得

> `Get-CopilotReport.ps1` を、まず -Apply なしで実行して、結果を説明して。問題がなければ -Apply で取得して、列の数（20）と行の数を確認して。

- 期待する結果: `output/copilot-usage-user-detail-d28.csv` ができる。
- うまくいかないとき: 403 や「管理者の承認が必要」は、[README のトラブルシュート](../README.md#トラブルシュート)を参照してください。

## 5. 部門別出力

> `Publish-DepartmentReports.ps1` を、-Apply -PrepareOnly で実行して。公開用と隔離の件数と、隔離の理由ごとの件数を教えて。

- 期待する結果: `output/department-reports` に部門別の CSV、`output/quarantine` に隔離 CSV。入力の件数＝公開用＋隔離。
- 注意: 隔離 CSV には、元の個人情報が含まれます。共有やアップロードはしないでください。

## 6. 配置

> `Publish-DepartmentReports.ps1` を、まず -Apply なしで実行して、結果を見せて。私が OK と言ったら、-Apply で SharePoint に配置して、読み戻しの結果を教えて。

- 期待する結果: 部門ごとのフォルダーに、固定のファイル名で配置される。再実行しても、ファイルの数は増えず、上書きになる。

## 7. サマリー

> `New-DepartmentSummary.ps1` を実行して、`output/summary` の最新のファイルを読んで、次の形で所見を作って。
> - ライセンスの割り当て状況（あれば）を 1 文で
> - 利用部門の上位 3 と、その特徴（1 人あたりのプロンプト数、利用のあった人数の割合）を、各 1〜2 文で
> - 前回から急に伸びた部門があれば、その部門と考えられる理由の候補（推測と分かるように）
> - 数値は表のとおりに書き、表にない数値や個人の情報は書かないこと

## 8. ライセンス数と所属一覧の一括取得（任意）

> 手元に所属一覧のファイルがないので、`Get-DepartmentMaster.ps1` をまず -Apply なしで実行して確認し、問題なければ `-Apply -Force`（必要なら `-UseExistingConsent`）で `Microsoft_365_Copilot` 保有者の所属一覧とライセンス割り当て数を一括取得して。

- 期待する結果: 1 人ずつの API 呼び出しを行わずに `data/dept-master.csv` と `output/summary/license-summary.json`（購入数・割り当て済み・未割り当て）が作られ、`New-DepartmentSummary.ps1` のサマリー HTML にもライセンス表が載ります。
- 注意: 複数の Copilot ライセンスがある環境では、`config.json` の `copilotSkuPartNumbers` または `-SkuPartNumber` で指定できます。
- 参考: [subscribedSkus を一覧表示する](https://learn.microsoft.com/ja-jp/graph/api/subscribedsku-list)

## 9. 環境への合わせ込み

> 部門別の CSV のファイル名を `<形式>` に変えて。Pester のテストも直して、実行して。

> 部門名の表記ゆれ（`<例>`）を、同じ部門として扱うように、所属の一覧の読み込みを直して。

- 変更したら、PowerShell 7（Pester 5.5 以上）では `Invoke-Pester ./tests`、Windows PowerShell 5.1 では `.\tests\Invoke-Ps51Verification.ps1` を実行して、通ることを確認します（`.ps1` / `.psm1` は UTF-8 BOM 付きで保存します）。

## 10. 困ったとき

> `<エラーメッセージ>` が出た。README のトラブルシュートと docs/permissions.md を見て、原因の切り分けを、1 つずつ確認して。

> 取得が HTTP 502 で失敗した。再試行の動きを説明して、-Verbose で、再試行の様子を見せて。
