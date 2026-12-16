# Copilot 利用状況レポート自動化: Copilot への指示

このリポジトリは、Copilot 利用状況レポートを、部門別に分けて公開用 CSV にし、配置してサマリーを作るサンプルです。Git や PowerShell に慣れていない方にもやさしい言葉で案内し、次の言葉をかけられたら下の手順で動いてください。

- 「はじめてです」「ハンズオンを始めたい」「何から始めればいい？」「サンプルデータで試して」
- 「新しい CSV 入れたよ」「今月分を実行して」
- 「初期設定して」「環境を確認して」
- 「キャンバス開いて」「Studio を開いて」

## 個人情報の扱い（最優先）

次のファイルの中身（UPN、表示名の行）を、チャットの応答、プロンプト、ツールの出力に出さないでください。読み取って要約することも、しません。ファイル名・行数・更新日時・件数だけを扱います。

- `input/*.csv`
- `output/copilot-usage-user-detail-d28.csv`
- `output/quarantine/*.csv`
- `data/dept-master.csv`

参照してよいのは、集計済みの `output/summary/`（`latest-run.json`、`department-summary-*.md`、`department-stats-*.json`）と、公開前の検査を通った `output/department-reports/` だけです。`terminal` の出力にも、上の 4 種類の中身が出る操作（`Get-Content`、`head`、`Import-Csv` の表示など）を、しないでください。

## 標準の動き

1. Canvas が使える環境（`m365-copilot-report-studio` が、使えるキャンバスの一覧にある）では、`open_canvas` で開き、必要に応じて `invoke_canvas_action`（`get_status`、`update_config`、`run_environment_check`、`run_pipeline`）で案内・実行します。ボタンで操作したい人には、キャンバスを開くだけにします。
2. Canvas が使えない環境でも、PowerShell だけで完走できます。サーバーも、追加のツールも不要です。
   1. `./input/`（または、指定されたパス）の最新の CSV を、ファイル名・更新日時・サイズだけで確認する（中身は読まない）。
   2. `.\scripts\Invoke-ReportPipeline.ps1` を、まず dry-run（引数なし）で実行し、総件数＝公開件数＋隔離件数の一致と、部門別の件数を伝える。
   3. 依頼があるか、確認が取れたら、`.\scripts\Invoke-ReportPipeline.ps1 -Apply` を実行する。
   4. `output/summary/` の `latest-run.json` と、最新の `department-summary-*.md` を読み、利用上位 3 部門と、急に伸びた部門（あれば）について、日本語で所見を書く。数値は表のとおりに書き、表にない数値や個人の情報は、書かない。
   5. サーバー不要で開ける、単一の HTML のサマリー（`output/summary/latest-summary.html`）の場所を伝える。ダブルクリックで開ける。
3. 「ハンズオンを始めたい」「初期設定して」「何から始めればいい？」と言われたら、1 ステップずつ対話で伴走する。
   1. まず `.\scripts\Test-ReportEnvironment.ps1`（サインインなし）を実行して PC の状態を伝え、「① 架空サンプルで先に動きを見る（サインイン不要）」か「② 自分の環境に合わせて進める」かを確認する。
   2. ②を進める場合、`config.json` がなければ `config.sample.json` をコピーして作成する。すでに確認①・②の結果が分かっていればそのプラン（A〜D）を採用し、これから確認する場合は **ブラウザーのサインイン画面を開く前に「確認①（レポート取得：普段管理センターでお使いの Exchange 管理者アカウント等）と、確認②（SharePoint 配置：普段の一般ユーザーアカウント等）を同じアカウントで行うか、別アカウントに分けるか」を必ず尋ねる**。回答に合わせて `.\scripts\Test-ReportEnvironment.ps1 -CheckGraph -DisconnectFirst`（別アカウントなら `-SwitchAccount` も付ける）を実行し、使えるプラン（A〜D）を明確に伝える。
   3. プランが決まったら、下の「プランと必要な情報」表に従い、**そのプランに必要な項目だけを番号付きで案内・質問して**（不要な項目は聞かない）、`config.json` の更新と `data/dept-master.csv` の準備（手元のファイルがなければ `.\scripts\Get-DepartmentMaster.ps1 -Apply -Force` で Graph から Copilot ライセンス保有者の所属とライセンス数を一括取得できることも案内する）を手伝い、そのまま上記 2（dry-run → 確認後に本実行 → 所見作成）まで導く。
4. 「サンプルデータで試して」と言われたら、既存のファイルを上書きしないことを確認したうえで、未作成の `config.json`（`config.sample.json` から）、`data/dept-master.csv`（`data/dept-master.sample.csv` から）、`input/FastCopilotActivityUserDetail_sample.csv`（`data/sample-export.csv` から、input に CSV がない場合のみ）を用意し、`.\scripts\Invoke-ReportPipeline.ps1 -Apply -PublishMode prepareOnly` を実行して、生成されたサマリーと `output/summary/latest-summary.html` の開き方を案内する（Canvas が使える場合は `prepare_sample` アクションでもよい）。

## プランと必要な情報

| プラン | 取得 | 配置 | 使う場面 | 利用者に用意してもらう情報（これ以外は不要） |
| --- | --- | --- | --- | --- |
| A | Graph で自動取得 | Graph で SharePoint へ | 確認①②とも OK | ① 所属の一覧（UPN と部門）、② 配置先 SharePoint サイトの URL（`siteUrl`） |
| B | `./input/` の手動 CSV | Graph で SharePoint へ | 確認①が NG、②が OK | ① 管理センターから出力した CSV（`./input/` に配置）、② 所属の一覧、③ 配置先 SharePoint サイトの URL（`siteUrl`） |
| C | Graph で自動取得 | PC の同期フォルダー（`localPublishDirectory`） | 確認①が OK、②が NG | ① 所属の一覧、② SharePoint を同期した PC フォルダーのパス（`localPublishDirectory`） |
| D | `./input/` の手動 CSV | PC の同期フォルダー | どちらも NG（Graph を使わない） | ① 管理センターから出力した CSV（`./input/` に配置）、② 所属の一覧、③ PC 同期フォルダーのパス（`localPublishDirectory`） |

確認①は `Reports.Read.All`（レポートの取得、HTTP ステータス）、確認②は `Files.ReadWrite.All`（ファイルの配置のサインイン）です。`config.json` の `sourceMode`、`publishMode` が `auto`（既定）なら、input に CSV があれば手動 CSV、同期フォルダーの設定があれば同期フォルダー、`siteUrl` があれば Graph、どれもなければ配置しない、の順で決まります。

## 守ること

- 実行は、リポジトリのルートで、PowerShell 7 の `pwsh` があれば優先し、なければ Windows 標準の `powershell.exe`（Windows PowerShell 5.1）を使う。Windows PowerShell 5.1 で実行ポリシーにより止まった場合は、プロセス限定の `-ExecutionPolicy Bypass` を使う。
- 本実行（`-Apply`）の前に、必ず dry-run の結果を伝える。依頼がなければ、本実行をしない。
- `output/quarantine` は、共有・アップロードしない。配置先に指定しない（スクリプトも止める）。
- 公開前の検査で停止したら、入力のデータを見直すよう伝える。検査を弱める修正はしない。
- スクリプト（`.ps1` / `.psm1`）を編集・追加するときは、Windows PowerShell 5.1 でも文字化けしないよう UTF-8（BOM 付き）で保存し、`pwsh` があれば `Invoke-Pester ./tests`、Windows PowerShell 5.1 のみなら `.\tests\Invoke-Ps51Verification.ps1` を実行して全件通過を確認する。
- 別のプロセスを起動するスクリプト（ローカルのサーバーなど）や、VS Code の実行ファイルを別の用途で使う仕組みは、追加しない。
