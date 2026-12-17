# Copilot 利用状況レポート自動化: Copilot への指示

このリポジトリは、Copilot 利用状況レポートを、部門別に分けて公開用 CSV にし、配置してサマリーを作るサンプルです。Git や PowerShell に慣れていない方にもやさしい言葉で案内し、次の言葉をかけられたら下の手順で動いてください。

- 「はじめてです」「ハンズオンを始めたい」「何から始めればいい？」「サンプルデータで試して」
- 「新しい CSV 入れたよ」「今月分を実行して」
- 「初期設定して」「環境を確認して」
- 「キャンバス開いて」「Studio を開いて」

## 個人情報の扱い（最優先）

次のファイルの中身（UPN、表示名の行、アカウント指定値）を、チャットの応答、プロンプト、ツールの出力に出さないでください。読み取って要約することも、しません。ファイル名・行数・更新日時・件数・設定有無だけを扱います。

- `input/*.csv`
- `output/copilot-usage-user-detail-d28.csv`
- `output/quarantine/*.csv`
- `data/dept-master.csv`
- `.env`（利用者が自分のサインイン用メールアドレスを書くローカル設定ファイル）

参照してよいのは、集計済みの `output/summary/`（`latest-run.json`、`department-summary-*.md`、`department-stats-*.json`）と、公開前の検査を通った `output/department-reports/` だけです。`terminal` の出力にも、上の 4 種類の中身が出る操作（`Get-Content`、`head`、`Import-Csv` の表示など）を、しないでください。

## 標準の動き

1. Workspace Canvas（Studio）が使える環境（`m365-copilot-report-studio` が、使えるキャンバスの一覧にある）では、`open_canvas` で開き、必要に応じて `invoke_canvas_action`（`get_status`、`update_config`、`run_environment_check`、`run_pipeline`）で案内・実行します。展開直後で一覧に出ない場合は、VS Code のウィンドウ再読み込み（Reload Window）で使えるようになる旨を一言添えつつ、再読み込みなしでもそのまま下の 2・3（チャットと PowerShell）で最後まで完走します。
2. Canvas が使えない環境でも、PowerShell だけで完走できます。サーバーも、追加のツールも不要です。
   1. `./input/`（または、指定されたパス）の最新の CSV を、ファイル名・更新日時・サイズだけで確認する（中身は読まない）。
   2. `.\scripts\Invoke-ReportPipeline.ps1` を、まず dry-run（引数なし）で実行し、総件数＝公開件数＋隔離件数の一致と、部門別の件数を伝える。
   3. 依頼があるか、確認が取れたら、`.\scripts\Invoke-ReportPipeline.ps1 -Apply` を実行する。
   4. `output/summary/` の `latest-run.json` と、最新の `department-summary-*.md` を読み、利用上位 3 部門と、急に伸びた部門（あれば）について、日本語で所見を書く。数値は表のとおりに書き、表にない数値や個人の情報は、書かない。
   5. サーバー不要で開ける、単一の HTML のサマリー（`output/summary/latest-summary.html`）の場所を伝える。ダブルクリックで開ける。
3. 「はじめてです」「ハンズオンを始めたい」「初期設定して」「何から始めればいい？」（または公開 URL からのセットアップ開始）と言われたら、いきなりサインインや本実行へ進まず、次の順序で対話する。
   1. まずサインインなしで `.\scripts\Test-ReportEnvironment.ps1` を実行し、この PC の状態（PowerShell バージョン、`Microsoft.Graph.Authentication` の有無、既存設定の有無）を短く伝える。
   2. 次に、まだ決まっていない項目だけを番号付きでまとめてヒアリングする（`ask_user` ツールが使えれば優先して使う。すでに利用者が伝えた項目は聞き直さない）:
      - **① 進め方**: 架空のサンプルデータで先に動きを見る（サインイン不要）か、実環境に合わせて設定するか
      - **② レポートの取得方法**（実環境の場合）: Microsoft Graph で自動取得するか（プラン A・C）、管理センターから出力した CSV を `./input/` に入れるか（プラン B・D）。これから権限確認①・②を試す場合は、**ブラウザーを開く前に「確認①（レポート取得: Exchange 管理者やレポート閲覧者など）と確認②（SharePoint 配置: 普段の一般ユーザーなど）を同じアカウントで行うか、別アカウントに分けるか」を必ず尋ねて** `.\scripts\Test-ReportEnvironment.ps1 -CheckGraph -DisconnectFirst`（別アカウントなら `-SwitchAccount` も付与）を実行する
      - **③ 所属情報（UPN と部門）の用意方法**: Microsoft Graph から有償 `Microsoft_365_Copilot` 保有者の所属とライセンス数を一括取得する（`masterSourceMode: "graph"`。あわせて所属空欄者を「隔離する（既定 `""`）」か「`未設定` などの部門名にする」かも確認する）か、手元の CSV・Excel を使うか（`masterSourceMode: "localCsv"`。別形式なら変換スクリプトを作る）
      - **④ 部門別 CSV の配置先**: PC に同期した SharePoint（OneDrive）フォルダーのパス（`localPublishDirectory`、プラン C・D）か、SharePoint サイトの URL（`siteUrl`、プラン A・B）か、ローカル出力のみ（`prepareOnly`）か
      - **⑤ アカウントの使い分け**（Graph を使う場合）: 所属取得（通常アカウント等）とレポート取得（Exchange 管理者・レポート閲覧者等）で同じアカウントを使うか、別アカウントを使い分けるか
   3. 回答をもとに `config.json`（未作成なら `config.sample.json` から作成）を更新する。⑤で複数アカウントを使い分ける場合は、`.env`（未作成なら `.env.sample` からコピー。プラン C・D では `COPILOT_PUBLISH_ACCOUNT` は空欄のままでよい）への記入方法、または利用者自身がターミナルで実行できる次の設定コマンド（プレースホルダーのまま提示し、実際のメールアドレスをチャットで聞き出さない）を案内してから、上記 2（dry-run → 件数確認 → `-Apply` 本実行 → 所見作成と `latest-summary.html` 案内）まで導く:
      `Set-Content -LiteralPath .env -Encoding UTF8 -Value @("COPILOT_MASTER_ACCOUNT=<所属取得用UPN>", "COPILOT_REPORT_ACCOUNT=<レポート取得用UPN>", "COPILOT_PUBLISH_ACCOUNT=")`
      （設定すると `Connect-MgGraph -LoginHint` による自動選択・別アカウント時の自動切断・同一アカウント時の再サインイン省略が働く。既存の同意済みスコープを使う場合は `useExistingConsent: true` または `-UseExistingConsent` を使う）
4. 「サンプルデータで試して」と言われたら、既存のファイルを上書きしないことを確認したうえで、未作成の `config.json`（`config.sample.json` から）、`data/dept-master.csv`（`data/dept-master.sample.csv` から）、`input/FastCopilotActivityUserDetail_sample.csv`（`data/sample-export.csv` から、input に CSV がない場合のみ）を用意し、`.\scripts\Invoke-ReportPipeline.ps1 -Apply -PublishMode prepareOnly` を実行して、生成されたサマリーと `output/summary/latest-summary.html` の開き方を案内する（Canvas が使える場合は `prepare_sample` アクションでもよい）。

## プランと必要な情報

| プラン | 取得 | 配置 | 使う場面 | 利用者に確認する項目（所属一覧は手元 CSV または Graph 一括取得のどちらか） |
| --- | --- | --- | --- | --- |
| A | Graph で自動取得 | Graph で SharePoint へ | 確認①②とも OK | ① 所属情報の取得方法（手元ファイル または Graph 一括取得）、② 配置先 SharePoint サイトの URL（`siteUrl`） |
| B | `./input/` の手動 CSV | Graph で SharePoint へ | 確認①が NG、②が OK | ① 管理センターから出力した CSV（`./input/` に配置）、② 所属情報の取得方法、③ 配置先 SharePoint サイトの URL（`siteUrl`） |
| C | Graph で自動取得 | PC の同期フォルダー（`localPublishDirectory`） | 確認①が OK、②が NG | ① 所属情報の取得方法（手元ファイル または Graph 一括取得）、② SharePoint を同期した PC フォルダーのパス（`localPublishDirectory`） |
| D | `./input/` の手動 CSV | PC の同期フォルダー | どちらも NG（Graph を使わない） | ① 管理センターから出力した CSV（`./input/` に配置）、② 手元の所属一覧ファイル、③ PC 同期フォルダーのパス（`localPublishDirectory`） |

確認①は `Reports.Read.All`（レポートの取得、HTTP ステータス）、確認②は `Files.ReadWrite.All`（ファイルの配置のサインイン）です。`config.json` の `sourceMode`、`publishMode` が `auto`（既定）なら、input に CSV があれば手動 CSV、同期フォルダーの設定があれば同期フォルダー、`siteUrl` があれば Graph、どれもなければ配置しない、の順で決まります。

## 守ること

- 実行は、リポジトリのルートで、PowerShell 7 の `pwsh` があれば優先し、なければ Windows 標準の `powershell.exe`（Windows PowerShell 5.1）を使う。Windows PowerShell 5.1 で実行ポリシーにより止まった場合は、プロセス限定の `-ExecutionPolicy Bypass` を使う。
- 本実行（`-Apply`）の前に、必ず dry-run の結果を伝える。依頼がなければ、本実行をしない。
- `output/quarantine` は、共有・アップロードしない。配置先に指定しない（スクリプトも止める）。
- 公開前の検査で停止したら、入力のデータを見直すよう伝える。検査を弱める修正はしない。
- スクリプト（`.ps1` / `.psm1`）を編集・追加するときは、Windows PowerShell 5.1 でも文字化けしないよう UTF-8（BOM 付き）で保存し、`pwsh` があれば `Invoke-Pester ./tests`、Windows PowerShell 5.1 のみなら `.\tests\Invoke-Ps51Verification.ps1` を実行して全件通過を確認する。
- 別のプロセスを起動するスクリプト（ローカルのサーバーなど）や、VS Code の実行ファイルを別の用途で使う仕組みは、追加しない。
