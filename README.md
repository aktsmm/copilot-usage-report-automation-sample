# Copilot 利用状況レポートの自動化（サンプル）

Microsoft 365 Copilot の利用状況レポートを、所属（部門）ごとに分けて個人情報を除いた CSV にし、SharePoint（または PC の同期フォルダー）へ配置して、上位部門などのサマリーまで自動で作るサンプルです。

## はじめての方へ（コマンドを覚えなくても大丈夫です）

### 公開 URL から始める場合（スタートプロンプト）

空の作業用フォルダーを VS Code で開き、**GitHub Copilot のチャット欄（Agent モード）**に次の文をそのまま貼り付けて送ると、リポジトリの取得・環境確認・必要な項目のヒアリングから自動で始まります（`git` がない PC でも ZIP で展開します）。

```text
空の作業用フォルダーを開いています。次のリポジトリをこのフォルダー直下に取得・展開して、セットアップと実行を対話で案内してください。
https://github.com/aktsmm/copilot-usage-report-automation-sample

1. git が使えれば `git clone https://github.com/aktsmm/copilot-usage-report-automation-sample.git .`、git が無ければ PowerShell で `https://github.com/aktsmm/copilot-usage-report-automation-sample/archive/refs/heads/main.zip` をダウンロードし、展開された `copilot-usage-report-automation-sample-main` の中身をこの作業フォルダー直下へ移してください（二重フォルダーにしないこと）。
2. 展開したら、最初に `.github/copilot-instructions.md` と `README.md` を読み、個人情報の保護ルール（CSV や .env 内のメールアドレス・氏名をチャットやターミナルに一切出さないこと）を守ってください。
3. まずサインインなしで `.\scripts\Test-ReportEnvironment.ps1` を実行してこの PC の状態を伝え、そのあと必要な項目（①架空サンプルで試すか実環境で進めるか、②レポート取得方法、③所属情報・ライセンス数の取得方法、④配置先、⑤複数アカウントの使い分け有無）を番号付きでヒアリングして進めてください。
```

### すでにこのフォルダーを VS Code で開いている場合

まずは **GitHub Copilot のチャット欄**に次のような一言を送ってみてください。必要な準備やコマンド実行を Copilot が案内・代行します。

- **まずは手元の架空データで動きを見たいとき**（サインイン不要・安全）
  `サンプルデータで試して`
- **ボタン画面（Studio）で操作したいとき**（Workspace Canvas 対応の VS Code の場合）
  `キャンバス開いて`
- **自分の環境に合わせて順番にナビゲートしてほしいとき（当日ハンズオン向け）**
  `ハンズオンを始めたい！何から進めればいい？`
  （どのアカウントでサインインするかの確認 → プラン A〜D の判定 → 必要な情報だけのヒアリング → 実行まで順番に案内します）
- **管理センターからダウンロードした CSV を `input` フォルダーに入れたあと**
  `新しい CSV 入れたよ`

```
1 取得 または CSV の取り込み  →  2 所属付加・部門別出力  →  3 配置  →  4 サマリー（上位 3・急に伸びた部門）
```

| 工程 | スクリプト | 内容 |
| --- | --- | --- |
| 全体 | `scripts/Invoke-ReportPipeline.ps1` | 工程 1〜4 を、1 コマンドで実行する（既定は dry-run、`-Apply` で本実行、`-RefreshMasterFromGraph` で所属一覧とライセンス数も同時更新）。個人情報を含まない実行結果を `output/summary/latest-run.json` に残す |
| 診断 | `scripts/Test-ReportEnvironment.ps1` | 実行環境と権限（確認①②）を診断し、使えるプラン（A〜D）を示す |
| 0（任意） | `scripts/Get-DepartmentMaster.ps1` | Microsoft Graph（`subscribedSkus` / `users`）から、Copilot ライセンスの購入・割当数と、ライセンス保有者の所属一覧（`data/dept-master.csv`）をページング一括取得する（1 人ずつの API 呼び出しはしない） |
| 1 | `scripts/Get-CopilotReport.ps1` | 直近 28 日のレポート（Graph v1.0）を取得し、現行の管理センターの CSV と同じ 20 列・列順で保存する |
| 2・3 | `scripts/Publish-DepartmentReports.ps1` | 所属の一覧（UPN と部門）と突合し、部門別の公開用 CSV と、隔離 CSV を作る。公開前の検査を通ったものだけを、配置する |
| 4 | `scripts/New-DepartmentSummary.ps1` | 部門別の CSV から、利用部門の上位 3 と、前回から急に伸びた部門の、簡易なサマリー（Markdown と、サーバー不要の単一 HTML）を作る |

毎回同じ結果になる処理は、スクリプトが行います。GitHub Copilot には、指示の受付、スクリプトの修正、エラーの調査、サマリーの所見の作成を任せます。

## 3 つの使い方

| # | 使い方 | 内容 |
| --- | --- | --- |
| ① | Workspace Canvas でボタンを押す | VS Code で、Canvas に対応した GitHub Copilot（`.github/extensions/m365-copilot-report-studio`）を使い、「キャンバス開いて」と頼む。初回に設定と `.env`（アカウント自動切替）を画面から保存すれば設定欄は自動で折りたたまれ、次回からは最上部の「▶ 今月分を本実行」ボタン 1 つで実行し、「サマリー HTML を開く」ですぐ閲覧できる。個人名・生のメールアドレスは画面に出ない |
| ② | Copilot のチャットに「新しい CSV 入れたよ」と頼む | `.github/copilot-instructions.md` に従い、Copilot が、`./input/` の最新の CSV を確認し、`Invoke-ReportPipeline.ps1`（まず dry-run、依頼があれば `-Apply`）を実行して、サマリーの所見を日本語で示す。Canvas が使えない環境でも、PowerShell だけで完走する |
| ③ | PowerShell で `Invoke-ReportPipeline.ps1` を実行する | 下の「実際の環境で使う」を参照 |

Canvas が使えない環境では、②か③で、同じ処理を実行できます（追加のサーバーやツールは、要りません）。サマリーは、`output/summary/latest-summary.html`（スクリプトも外部への通信もない、単一の HTML）を、ダブルクリックで開いて見られます。

## プランの早見表

実行環境の権限に合わせて、取得元と配置先を選びます。`Test-ReportEnvironment.ps1 -CheckGraph` が、確認①（`Reports.Read.All` で取得できるか）と、確認②（`Files.ReadWrite.All` でサインインできるか）から、プランを示します（詳細は、[docs/permissions.md](docs/permissions.md)）。

| プラン | 取得 | 配置 | 使う場面 |
| --- | --- | --- | --- |
| A | Graph で自動取得 | Graph で SharePoint へ | 確認①②とも OK |
| B | `./input/` に入れた、管理センターの CSV | Graph で SharePoint へ | 確認①が NG、②が OK |
| C | Graph で自動取得 | PC の同期フォルダー（`localPublishDirectory`） | 確認①が OK、②が NG |
| D | `./input/` に入れた、管理センターの CSV | PC の同期フォルダー | どちらも NG（Graph にも、Microsoft.Graph.Authentication にも依存しない） |

`sourceMode`・`publishMode` が `auto`（既定）なら、input に CSV があれば手動 CSV（なければ Graph）、`localPublishDirectory` があれば同期フォルダー、`siteUrl`（`contoso` 以外）があれば Graph、どれもなければ配置しない、の順で決まります。

## 前提

- Windows、PowerShell 7.2 以上推奨（Windows 標準の Windows PowerShell 5.1 でもそのまま動作します。匿名 ID の塩の保護に、Windows の DPAPI を使います）
- Microsoft Graph PowerShell SDK（`Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`）。**PowerShell 7 と Windows PowerShell 5.1 はモジュールの保存先が別**なので、当日実行に使う方の PowerShell で導入してください。プラン D（Graph を使わない）では不要です。
- テスト用に、PowerShell 7 では Pester 5.5 以上（Windows PowerShell 5.1 単体でも `.\tests\Invoke-Ps51Verification.ps1` で検証できます）
- 権限: 管理者の同意と、実行者のロールが必要です（プラン A・B・C）。[docs/permissions.md](docs/permissions.md) を参照してください。

## 当日の進め方

1. 手順 0（最短確認）で、取得できることを確かめます。
2. 「実際の環境で使う」の手順 1〜6 を、順に進めます。
3. GitHub Copilot への頼み方の例は、[docs/copilot-prompts.md](docs/copilot-prompts.md) にあります。そのまま使う必要はなく、言い換えて構いません。ライセンス数の取得（任意）の例も含みます。

Copilot のチャットに読み込ませる情報（UPN、表示名、所属の一覧など）の範囲は、組織の方針に合わせて決めてください。

## 手順 0: 事前の権限チェック（確認①・確認②）

どのプラン（A〜D）で進めるかを決めるため、PowerShell（PowerShell 7 または Windows PowerShell 5.1）で次のスクリプトを実行すると、**確認①（レポート取得）** と **確認②（SharePoint 配置）** をまとめて診断できます（読み取り・サインイン確認のみで、環境の設定は変更されません）。

```powershell
# Windows PowerShell 5.1 で「スクリプトの実行が無効」と出た場合は、先に次の 1 行を実行します（開いているウィンドウだけに効きます）
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass

.\scripts\Test-ReportEnvironment.ps1 -CheckGraph
```

個別のコマンドで 1 つずつ確かめる場合は、次を実行してください。

**【確認①：レポート取得の確認】**（当日レポート取得に使う予定のアカウントでサインインします。普段 M365 管理センターでお使いの「Exchange 管理者」アカウントがあれば、そちらでそのまま確認いただけます）

```powershell
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null;
Set-MgGraphOption -DisableLoginByWAM $true;
Connect-MgGraph -Scopes "Reports.Read.All" -NoWelcome -ContextScope Process;
if (Get-MgContext) {
    $uri = "https://graph.microsoft.com/v1.0/copilot/reports/getMicrosoft365CopilotUsageUserDetail(period='D28')";
    $r = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType HttpResponseMessage -SkipHttpErrorCheck;
    [int]$r.StatusCode
}
```

**【確認②：SharePoint 配置の確認】**（当日 SharePoint へのアップロードに使う予定のアカウント＝普段の一般ユーザーアカウント等でサインインします）

```powershell
Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null;
Set-MgGraphOption -DisableLoginByWAM $true;
Connect-MgGraph -Scopes "Files.ReadWrite.All" -NoWelcome -ContextScope Process;
if (Get-MgContext) {
    (Get-MgContext).Scopes -contains "Files.ReadWrite.All"
}
```

| 結果 | 意味 |
| --- | --- |
| 確認①が `200` | レポート取得の管理者同意もロールも揃っています（プラン A・C が使えます） |
| 確認①が `403` | 管理者同意は通っています。Exchange 管理者でサインインするか、作業担当者に「レポート閲覧者（Reports Reader）」ロールを付与すると取得できます |
| ブラウザーで「管理者の承認が必要」（赤字エラー） | アプリへの管理者の同意が未設定です。同意が間に合わない場合も、手動 CSV や PC 同期フォルダーを使うプラン B・C・D でそのまま進められます |
| 確認②が `True` | SharePoint 自動配置用のスコープも利用可能です（配置先サイトの編集メンバーであれば配置できます） |
| 確認①が `502` | Graph 側の一時的な失敗です。数秒おいてもう一度実行します（本実行スクリプトは自動で最大 5 回再試行します） |

詳細は、[docs/permissions.md](docs/permissions.md) を参照してください。

## まず試す（サインインなし・架空のデータ）

サインインも Graph の呼び出しもせず、同梱の架空のデータで、工程 2〜4 を試せます（プラン D の動作確認にもなります）。

```powershell
Copy-Item config.sample.json config.json
Copy-Item data/sample-export.csv input/FastCopilotActivityUserDetail_sample.csv
Copy-Item data/dept-master.sample.csv data/dept-master.csv

.\scripts\Invoke-ReportPipeline.ps1                                   # 検査だけ（dry-run）
.\scripts\Invoke-ReportPipeline.ps1 -Apply -PublishMode prepareOnly   # 部門別 CSV、隔離 CSV、サマリーを output に作る（配置しない）
```

`output/summary/latest-summary.html` を開くと、サマリーを見られます。自動テストは、次のとおりです（架空のデータだけを使います）。

```powershell
Invoke-Pester ./tests                      # PowerShell 7（Pester 5.5 以上）
.\tests\Invoke-Ps51Verification.ps1        # Windows PowerShell 5.1 / PowerShell 7 共通の自己完結型検証
```

## 実際の環境で使う

1. `config.sample.json` を `config.json` にコピーして、値を書き換えます。

   | 項目 | 内容 |
   | --- | --- |
   | `tenantId` | テナント ID。省略すると、サインインしたテナントを使う |
   | `sourceMode` | 取得元。`auto`（既定。input に CSV があれば `localCsv`、なければ `graph`）、`graph`、`localCsv` |
   | `inputDirectory` | 管理センターの CSV を入れるフォルダー。既定は `./input`（最新の CSV を使う。ファイル名は、そのままでよい） |
   | `publishMode` | 配置先。`auto`（既定。`localPublishDirectory` があれば `localFolder`、`siteUrl` があれば `graph`、なければ `prepareOnly`）、`graph`、`localFolder`、`prepareOnly` |
   | `siteUrl` | 配置先の SharePoint サイトの URL（例: `https://<テナント>.sharepoint.com/sites/<サイト>`） |
   | `localPublishDirectory` | PC の同期フォルダー（OneDrive や SharePoint を同期したフォルダー）のパス。`<部門>\copilot-usage-user-detail-d28.csv` の形で配置する |
   | `uploadScopes` | Graph での配置に使うスコープ。既定は `["Files.ReadWrite.All"]`（`["Sites.Selected"]` も使える。[docs/permissions.md](docs/permissions.md)） |
   | `disableWam` | Windows の WAM（既存のサインインの引き継ぎ）を使わず、ブラウザーでサインインする。既定は `true` |
   | `dataDirectory` | 保存先。既定は `./output` |
   | `masterPath` | 所属の一覧。既定は `./data/dept-master.csv` |
   | `masterSourceMode` | 所属一覧の取得元。`localCsv`（既定。手元の CSV を使う）または `graph`（本実行時に Graph からライセンス保有者の所属一覧とライセンス数を一括取得する） |
   | `useExistingConsent` | `masterSourceMode` が `graph` のとき、引数なし `Connect-MgGraph` と同じ「既に同意済みのスコープ」でサインインするかどうか。既定は `false` |
   | `copilotSkuPartNumbers` | `masterSourceMode` が `graph`（または `Get-DepartmentMaster.ps1`）のときに絞り込むライセンス名。既定は `["Microsoft_365_Copilot"]` |
   | `emptyDepartmentLabel` | Graph から取得した所属（`Department`）が空欄のユーザーに付ける部門名。既定は `""`（空のまま出力し、公開前検査で隔離側に回す。`"未設定"` や `"Not Found"` などを指定すると、その部門名として出力できる） |
   | `minUsers` | 利用者がこの人数に満たない部門は、サマリーの順位と比較から除く。既定は 3 |

   **【複数アカウントを使い分ける場合の自動選択・自動切り替え設定（任意・推奨）】**
   所属取得（普段のアカウント）とレポート取得（Exchange 管理者やレポート閲覧者アカウント）のようにサインインするアカウントが異なる場合、`.env.sample` を `.env` にコピーしてメールアドレスを書いておく（または下の PowerShell コマンドを実行する）と、ブラウザーでのアカウント自動選択（`-LoginHint`）・工程間の自動切り替え・同一アカウント時の再サインイン省略が自動で働きます（`.env` は Git 管理対象外です。パスワードは書かないでください）。

   ```powershell
   # 永続化する場合（リポジトリ直下の .env に保存）
   Copy-Item .env.sample .env
   # または開いている PowerShell ウィンドウだけで設定する場合
   $env:COPILOT_MASTER_ACCOUNT = "普段のアカウント@contoso.com";
   $env:COPILOT_REPORT_ACCOUNT = "Exchange管理者アカウント@contoso.com";
   ```

2. 所属の一覧 `data/dept-master.csv` を用意します。
   - **Entra ID（Microsoft Graph）からライセンス保有者の所属とライセンス数を一括取得する場合**（手元に一覧ファイルがない場合）:
     ```powershell
     .\scripts\Get-DepartmentMaster.ps1 -Apply -Force
     # 既にテナントで同意済みのスコープ（引数なし Connect-MgGraph と同等）を使う場合:
     .\scripts\Get-DepartmentMaster.ps1 -Apply -Force -UseExistingConsent
     ```
     あわせて `output/summary/license-summary.json`（有効数・割り当て済み・未割り当て）も保存され、サマリー HTML にも自動で表示されます。`config.json` の `masterSourceMode` を `"graph"` にすると、`Invoke-ReportPipeline.ps1 -Apply` の中で毎回自動更新できます。
   - **手元のファイルから用意する場合**: `data/dept-master.sample.csv` を参考に、列は `UserPrincipalName` と `Department` の 2 つにします（`UPN`、`メールアドレス`、`部門`、`所属` などの列名も使えます）。整った形でなくてよく、GitHub Copilot に作らせることもできます。部門名の表記（大文字小文字）は、出力の `Department` 列と部門フォルダー名に、そのまま使います（突合だけ、大文字小文字を区別しません）。

3. 診断します（任意）。

   ```powershell
   .\scripts\Test-ReportEnvironment.ps1               # この PC の状態だけ（サインインなし）
   .\scripts\Test-ReportEnvironment.ps1 -CheckGraph   # 確認①②（ブラウザーのサインインが開く）
   ```

4. 一気通貫で実行します。

   ```powershell
   .\scripts\Invoke-ReportPipeline.ps1          # dry-run（検査だけ。配置しない）
   .\scripts\Invoke-ReportPipeline.ps1 -Apply   # 本実行（取得または CSV の取り込み、部門別出力、配置、サマリー）
   ```

   `-SourceMode`、`-PublishMode`、`-InputCsvPath` で、設定を一時的に上書きできます。取得と配置で、別のアカウントを使うときは、`-DisconnectFirst` で、既存の接続を切ってからサインインします。`output/quarantine` の隔離 CSV で、所属が見つからなかった人などを確認します。

   工程ごとに実行する場合は、次のとおりです。

   ```powershell
   .\scripts\Get-CopilotReport.ps1 -Apply                       # Graph で取得して保存（既存のファイルは、-Force がなければ上書きしない）
   .\scripts\Publish-DepartmentReports.ps1 -Apply -PrepareOnly   # 部門別出力と検査だけ（配置しない）
   .\scripts\Publish-DepartmentReports.ps1 -Apply                # 配置（publishMode に従う）
   .\scripts\New-DepartmentSummary.ps1                           # サマリー
   ```

   配置は、固定のファイル名で、既存のファイルに上書きするので、同じ入力で再実行しても、ファイル数は増えません。配置のあと、内容を読み戻して、一致を確認します（同期フォルダーへの配置は、一時ファイルに書いて検査し、SHA-256 が一致してから、置き換えます）。

   サマリーは、実行のたびに、集計の記録（`department-stats-<日付>.json`）を残します。次回の実行で、直前の記録と比べて、プロンプト数が伸びた部門を出します。28 日より短い間隔で実行すると、集計の範囲が重なり、差は小さく出ます。

## 部門別の CSV の仕様

- 公開用 CSV は、現行の 20 列から、`User Principal Name` と `Display Name` を外し、`Department`（部門名。所属の一覧の表記のまま）と `Anonymous ID` を加えた 20 列です。
- 取り込む CSV（管理センターの CSV）は、列名で必要な 20 列を取り出します。列が増えていても（21 列以上でも）、`Report Period` が `28` でも `D28` でも、BOM の有無によらず、取り込めます。28 日以外の期間は、停止します。
- `Anonymous ID` は、正規化した UPN と固定の塩を連結した SHA-256 の先頭 12 文字です。塩は、最初の実行で作り、`output/quarantine/anonymous-id-salt.bin` に、実行した OS ユーザーだけが復号できる形で保存します。削除すると、ID が変わります。これは仮名化で、再識別を完全に防ぐものではありません。
- 次の人は、公開せず、隔離します。UPN が空、所属の一覧にない、部門が空、部門が食い違う、レポート内で UPN が重複している。
- 配置の前に、次を検査し、1 件でも不合格なら、配置を始めません（行数に比例した時間で終わります。5 万行台でも、数秒です）。
  - 列名と列順が許可リストと一致する。
  - どのセルにも `@` がない。
  - 型が正しい（数値の列は、非負整数か空。日付の列は、空か日付形式。`Anonymous ID` は、12 桁の 16 進数。`Department` は、所属の一覧にある部門）。
  - 元の表示名と UPN に、どのセルも完全一致しない（部分一致では見ないので、`ABE` などの表示名や、`IT` などの部門名を、誤検知しません）。
- 隔離 CSV には、元の個人情報が含まれます。`output/quarantine` を、共有・アップロードしないでください。同期フォルダーの配置先に、`output/quarantine` と `input` は、指定できません。
- 共有の設定は、変更しません。

## サマリーの所見を GitHub Copilot に作らせる

`New-DepartmentSummary.ps1` が作る表は、部門ごとの集計で、個人の情報を含みません。所見の文章は、この表を GitHub Copilot に渡して作ります。出力は、毎回変わりうるため、確認してから使ってください。

```text
output/summary の最新の department-summary-*.md を読んで、次の形で所見を作ってください。
- ライセンスの割り当て状況（あれば）を 1 文で
- 利用部門の上位 3 と、その特徴（1 人あたりのプロンプト数、利用のあった人数の割合）を、各 1〜2 文で
- 前回から急に伸びた部門があれば、その部門と考えられる理由の候補（推測と分かるように）
- 数値は、表のとおりに書き、表にない数値や個人の情報は、書かないこと
```

## 動作確認の状況

- 架空のデータでの自動テスト: PowerShell 7.6（Pester 6.2.0、59 件）および Windows PowerShell 5.1（`tests/Invoke-Ps51Verification.ps1`、47 項目）で通過、両環境の出力 CSV・HTML の SHA-256 一致を確認（Pester 5.5 は未確認）
- 5 万行台の規模（52,114 行 × 20 列の合成データ。UPN と表示名は架空。`ABE`、`BABA`、`IT`、日本語の部門名を含む）の一気通貫（同期フォルダーへの配置）は、このリポジトリの作者の PC（Windows）で、PowerShell 7.6（約 17 秒）および Windows PowerShell 5.1（約 14 秒）の双方で完了しました（実行環境の速度で、前後します）。
- Workspace Canvas（`.github/extensions/m365-copilot-report-studio`）は、`pwsh` がある環境では PowerShell 7 を、`pwsh` がない Windows 環境では自動的に `powershell.exe`（Windows PowerShell 5.1）へ切り替えて実行できることを確認しました。
- 検証用の Microsoft Entra テナント（架空のデータ）で、実行者（レポート閲覧者のロール）として、プラン A〜D を、通しで確認しました（デバイスコード方式のサインイン。各 1〜2 回の観測）。
  - プラン A: Graph で取得し、Graph で SharePoint へ配置（`Files.ReadWrite.All`）。2 回目は、同じアイテム ID に上書きされ、内容のハッシュが同一。
  - プラン B: 余分な列が 1 列あり、`Report Period` が `D28` の、管理センター風の CSV を取り込み、Graph で配置。
  - プラン C: Graph で取得し、同期フォルダー（ローカルのフォルダー）へ配置。2 回実行して、ファイル数とハッシュが同一。
  - プラン D: Microsoft.Graph.Authentication を読み込めない状態で、CSV の取り込みから同期フォルダーへの配置まで、サインインなしで完走。
- 確認②（`Files.ReadWrite.All`）は、検証用テナントでは、組織全体の同意がないと、非管理者の実行者のサインインがブロックされました（[docs/permissions.md](docs/permissions.md)）。
- Workspace Canvas（`.github/extensions/m365-copilot-report-studio`）は、Node 単体・Canvas 対応ホスト・ブラウザー描画で、読み込み、開く、アクション、同じ `instanceId` での再オープン、設定保存後の折りたたみと「▶ 今月分を本実行」1 クリック導線、`.env` アカウント保存（画面には設定有無のみ表示し生メールアドレスは非表示）、`/latest-summary.html` 閲覧、不正な要求の拒否（トークンなし、`Origin` や `Host` が違う、許可されていない設定項目）を架空データで確認しました。
- 未確認: 通常のブラウザー方式のサインイン、502 の再試行の実動作、`Sites.Selected` での配置（今回のコードでは、未再確認）、利用者の環境（権限、条件付きアクセス、匿名化の設定、同意のポリシー）、Canvas に対応していない VS Code 以外の環境での Canvas。利用の前に、[docs/permissions.md](docs/permissions.md) の確認を行ってください。
- 既知の注意:
  - デバイスコード方式では、`tenantId` を指定すると、最初の Graph 呼び出しが失敗する場合がありました（`tenantId` を外すと成功）。通常のブラウザー方式では未確認です。
  - 共通アプリに `Files.ReadWrite.All` の同意が残っていると、`uploadScopes` を `Sites.Selected` にしても、トークンに両方の権限が付き、`Sites.Selected` の範囲の制限が効きません（[docs/permissions.md](docs/permissions.md)）。

## トラブルシュート

| 症状 | 原因と対処 |
| --- | --- |
| サインインで「管理者の承認が必要」（スクリプトは、しばらく待って「サインインに失敗しました」で停止） | アプリへの管理者の同意がありません（`Reports.Read.All`、場合により `Files.ReadWrite.All`）。[docs/permissions.md](docs/permissions.md) の「管理者が同意する方法」を参照。同意を出せない場合は、プラン B・C・D に切り替えられます |
| 取得が HTTP 403 | 実行者に、レポートを読めるロールがありません（グローバル閲覧者だけでは、ユーザー別の詳細は取得できません） |
| 取得が HTTP 502 | 一時的な失敗です。スクリプトは、最大 5 回まで自動で再試行します |
| 「UPN が実名ではありません」の警告 | レポートの匿名化が有効です。無効にしないと、所属と突合できません |
| サイトを取得できない | `siteUrl` が正しいか、配置先のサイトに、アプリと実行者の権限があるかを確認します |
| 公開前の検査で停止する | 公開用の CSV に、個人情報が残っています。入力のデータと所属の一覧を確認します |
| Windows PowerShell 5.1 で「スクリプトの実行が無効になっている」と出る | そのウィンドウで `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` を実行します。ZIP を展開した場合は `Get-ChildItem -Recurse *.ps1,*.psm1 \| Unblock-File` も実行します |

## ライセンス

[MIT](LICENSE)。このサンプルは、現状のまま提供されます。利用の前に、自分の環境で、内容と権限を確認してください。
