# 必要な権限と、確認の方法

このスクリプトを動かすために、あらかじめ整えておく権限のまとめです。画面の手順は、Microsoft Learn と、お渡しした手順書を参照してください。

## 権限は 2 種類です

| 種類 | 付与する対象 | 付与する方 | 内容 |
| --- | --- | --- | --- |
| ① アプリへの管理者の同意 | 共通アプリ「Microsoft Graph Command Line Tools」（組織で 1 回） | Microsoft Entra の管理者（グローバル管理者、クラウド アプリケーション管理者、アプリケーション管理者、AI 管理者など） | このアプリが、レポートを読む許可（`Reports.Read.All`）を使えるようにする |
| ② 実行者のロール | 実行者本人 | ロールの管理者 | レポート閲覧者などの Microsoft Entra ロール。①とは別に必要 |

管理者の同意があっても、一般の利用者がレポートを見られるようにはなりません。取得できるのは、必要なロールを持つ実行者だけです。

## 必要なもの

| # | 準備すること | 確認の方法 | 関連する Microsoft Learn |
| --- | --- | --- | --- |
| 1 | `Reports.Read.All` の管理者の同意 | `Connect-MgGraph -Scopes "Reports.Read.All"` でサインインし、「管理者の承認が必要」が出ないこと | [テナント全体の管理者の同意の付与](https://learn.microsoft.com/ja-jp/entra/identity/enterprise-apps/grant-admin-consent) |
| 2 | 実行者のロール | 管理センターの「レポート > 使用状況」で、Copilot のユーザー別の利用状況を見て、CSV にできること。最終的には、取得が成功すること | [利用状況レポートを読み取る API の承認](https://learn.microsoft.com/ja-jp/graph/reportroot-authorization) |
| 3 | レポートの匿名化の無効化 | 管理センターのレポートで、ユーザー名が実名で見えること。有効だと、UPN が 32 桁の英数字になり、所属と突合できない | [管理センターの利用状況レポート](https://learn.microsoft.com/ja-jp/microsoft-365/admin/activity-reports/activity-reports) |
| 4 | 配置先の書き込み | 配置先に、実行者が手動でファイルをアップロードできること | [SharePoint のサイトのアクセス許可](https://learn.microsoft.com/ja-jp/sharepoint/modern-experience-sharing-permissions) |
| 5 | 配置用のスコープ（`config.json` の `uploadScopes`） | 下の表を参照 | [OneDrive と SharePoint の Selected 権限](https://learn.microsoft.com/ja-jp/graph/permissions-selected-overview) |
| 6 | 所属の一覧（UPN と部門） | `data/dept-master.csv` を用意する。整った形でなくてよい | － |

### 実行者のロール

次のロールで、取得できることを確認しています（検証用のテナントでの観測）。

- 取得できた: レポート閲覧者、AI 管理者、Teams 管理者、Exchange 管理者、SharePoint 管理者
- 取得できなかった（HTTP 403）: グローバル閲覧者、利用状況の概要レポート閲覧者、ロールなし

公式には、ほかのロールの記載もあります。上の [利用状況レポートを読み取る API の承認](https://learn.microsoft.com/ja-jp/graph/reportroot-authorization) を参照してください。

### 配置用のスコープ

| `uploadScopes` | 管理者の同意 | 追加の作業 | 特徴 |
| --- | --- | --- | --- |
| `["Sites.Selected"]`（既定） | 必要 | 配置先のサイトに、アプリの書き込み（write）を付与する（Graph または PowerShell。管理センターの画面では設定できない） | 許可の範囲が、付与したサイトの中に限られる。範囲は、サイト単位で、フォルダー単位ではない |
| `["Files.ReadWrite.All"]` | 不要（委任の場合） | 実行者に、配置先への書き込み権限があること | 準備は少ないが、実行者がアクセスできるすべてのファイルが対象になる |

注意: 共通アプリ（Microsoft Graph Command Line Tools）に、別のスコープの同意（例: `Files.ReadWrite.All`）が組織で残っていると、`uploadScopes` を `Sites.Selected` にしても、サインイン後のトークンに両方の権限が付き、サイトへの付与がなくても配置が成功します（検証用の環境で 1 回の観測）。`Sites.Selected` の範囲の制限を使う場合は、他の配置用スコープの同意が残っていないことを確認してください。

## 同意を出せない場合

管理者の同意を出せない場合、Graph による自動取得は成立しません。次の方法があります。

1. 管理者の同意要求（申請）を有効にする。実行者が承認を依頼し、管理者が承認する。有効化にはグローバル管理者が必要で、反映まで最大 1 時間かかる。承認すると、レポートの読み取りのほか、`offline_access`、`profile`、`openid` も組織全体に付く。 [管理者の同意ワークフロー](https://learn.microsoft.com/ja-jp/entra/identity/enterprise-apps/configure-admin-consent-workflow)
2. 同意の範囲を、実行者 1 名に絞る（PowerShell または Graph で付与する）。 [単一ユーザーの代理で同意を付与する](https://learn.microsoft.com/ja-jp/entra/identity/enterprise-apps/grant-consent-single-user)
3. 管理センターから CSV を手動で取得し、`data` の形式に合わせて `output/copilot-usage-user-detail-d28.csv` に置く。取得は手作業のままで、所属の付加、部門別の出力、配置、サマリーは自動化できる。

## 管理者が同意する方法

組織全体の同意にするには、次の URL を管理者のブラウザーで開きます（`<テナント ID>` を置き換える）。範囲を `Reports.Read.All` だけに指定できます。

```
https://login.microsoftonline.com/<テナント ID>/v2.0/adminconsent?client_id=14d82eec-204b-4c2f-b7e8-296a70dab67e&scope=https://graph.microsoft.com/Reports.Read.All&redirect_uri=http://localhost
```

承諾のあと、localhost への接続エラーが表示されますが、同意は付与されています。

管理者が自分のアカウントで `Connect-MgGraph` を実行して許可する方法もありますが、「組織の代わりに同意する」のチェックは、特権ロール管理者以上にだけ表示されます。クラウド アプリケーション管理者などは、本人だけの同意になり、他のユーザーには効きません。 [同意画面のしくみ](https://learn.microsoft.com/ja-jp/entra/identity-platform/application-consent-experience)

エンタープライズ アプリの画面の「管理者の同意を与えます」ボタンは使わないでください。検証では、レポートの読み取りの許可が付かず、既存の同意が置き換わりました（1 回の観測）。
