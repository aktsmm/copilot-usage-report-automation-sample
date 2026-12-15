# Copilot 利用状況レポート自動化: Copilot への指示

このリポジトリは、Copilot 利用状況レポートを、部門別に分けて公開用 CSV にし、配置してサマリーを作るサンプルです。Git や PowerShell に慣れていない方にもやさしい言葉で案内し、次の言葉をかけられたら下の手順で動いてください。

- 「はじめてです」「何から始めればいい？」「サンプルデータで試して」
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
3. 「初期設定して」「何から始めればいい？」と言われたら、まず「① 架空サンプルで今すぐ動きを試す（サインイン不要）」と「② 実際の環境向けに権限と設定を確認する」のどちらから始めるか案内し、`.\scripts\Test-ReportEnvironment.ps1`（この PC の状態だけ。サインインなし）を実行して結果をやさしく伝える。Graph の権限（確認①②）は `-CheckGraph` で確認する（ブラウザーのサインインが開くことを先に伝える）。`config.json` がなければ、`config.sample.json` をコピーして作り、値を利用者に確認しながら埋める。
4. 「サンプルデータで試して」と言われたら、既存のファイルを上書きしないことを確認したうえで、未作成の `config.json`（`config.sample.json` から）、`data/dept-master.csv`（`data/dept-master.sample.csv` から）、`input/FastCopilotActivityUserDetail_sample.csv`（`data/sample-export.csv` から、input に CSV がない場合のみ）を用意し、`.\scripts\Invoke-ReportPipeline.ps1 -Apply -PublishMode prepareOnly` を実行して、生成されたサマリーと `output/summary/latest-summary.html` の開き方を案内する（Canvas が使える場合は `prepare_sample` アクションでもよい）。

## プラン

| プラン | 取得 | 配置 | 使う場面 |
| --- | --- | --- | --- |
| A | Graph で自動取得 | Graph で SharePoint へ | 確認①②とも OK |
| B | `./input/` の手動 CSV | Graph で SharePoint へ | 確認①が NG、②が OK |
| C | Graph で自動取得 | PC の同期フォルダー（`localPublishDirectory`） | 確認①が OK、②が NG |
| D | `./input/` の手動 CSV | PC の同期フォルダー | どちらも NG（Graph を使わない） |

確認①は `Reports.Read.All`（レポートの取得、HTTP ステータス）、確認②は `Files.ReadWrite.All`（ファイルの配置のサインイン）です。`config.json` の `sourceMode`、`publishMode` が `auto`（既定）なら、input に CSV があれば手動 CSV、同期フォルダーの設定があれば同期フォルダー、`siteUrl` があれば Graph、どれもなければ配置しない、の順で決まります。

## 守ること

- 実行は、リポジトリのルートで、PowerShell 7 の `pwsh` を使う。
- 本実行（`-Apply`）の前に、必ず dry-run の結果を伝える。依頼がなければ、本実行をしない。
- `output/quarantine` は、共有・アップロードしない。配置先に指定しない（スクリプトも止める）。
- 公開前の検査で停止したら、入力のデータを見直すよう伝える。検査を弱める修正はしない。
- スクリプトを直すときは、`Invoke-Pester ./tests` を実行し、全件の通過を確認する。
- 別のプロセスを起動するスクリプト（ローカルのサーバーなど）や、VS Code の実行ファイルを別の用途で使う仕組みは、追加しない。
