# Toolshare

NFCタグ（NTAG215等）と **Google Workspace for Education**（Google Apps Script / スプレッドシート / カレンダー / Gmail / People API）を連携させた、大学・教育機関向けの軽量・サーバーレス備品貸出管理システムです。

専用リーダー端末や外部サーバーを用意せず、NFCタグと利用者のスマートフォンのみで運用できます。

> 本リポジトリは、実運用環境固有の値（スプレッドシートID、Webhook URL、学内ドメイン、管理者アカウント等）をプレースホルダ化した公開用テンプレートです。

---

## 主な機能

- **NFCタグ（／QRコード併用）による備品識別**：URLパラメータ（`?id=L1001` 等）付きのWebアプリを起動し、機材の誤認・略称記入を防止
- **ゼロインプット認証**：Google People APIで学内アカウントの氏名・メールアドレスを自動取得
- **2段階返却制御（対面ロック解除）**：貸出中は `ロックフラグ='Y'` となり借り主本人でも単独返却不可。窓口での現物確認後に管理者がロック解除（`unlockEquipment`）して返却を確定
- **返却期日の自動計算・UI制約**：原則17:00返却とし、日本の祝日・土日をGoogleカレンダーから取得して前営業日へ自動調整（Flatpickrで選択不可化）
- **自動メール通知・日次リマインダー**：貸出／返却確認メール、および毎朝9時の定期トリガーによる返却前日通知・期限超過催促メール
- **権限分離アーキテクチャ**：ユーザー権限で動作するメインアプリ（`toolshare-main`）と、管理者権限でメール送信・日次トリガーを担う中継アプリ（`toolshare-mailer`）の2構成

---

## システム構成

```mermaid
graph TD
    NFC["NFCタグ (NTAG215)"] -.-> Phone["スマートフォン"]
    Phone --> UI["Web UI (index.html)"]
    UI <-->|google.script.run| Main["toolshare-main<br/>(実行者: アクセスするユーザー)"]
    Main <--> People["Google People API"]
    Main <--> Cal["Googleカレンダー (日本の祝日)"]
    Main <-->|読み書き| Sheets[("Google スプレッドシート<br/>備品台帳・貸出履歴")]
    Main -->|UrlFetchApp POST| Mailer["toolshare-mailer<br/>(実行者: デプロイした管理者)"]
    Sheets -->|読み取り専用 / 日次トリガー| Mailer
    Mailer -->|GmailApp| Gmail["Gmail (確認・リマインダー送信)"]
```

---

## ディレクトリ構成

```text
Toolshare/
├── README.md
├── LICENSE
├── .gitignore
├── toolshare-main/           # WebアプリA（実行者：アクセスするユーザー）
│   ├── Code.gs               # メインロジック
│   ├── index.html            # フロントエンドUI
│   ├── terms.html            # 利用規約テンプレート
│   └── appsscript.json       # マニフェスト（最小権限スコープ）
├── toolshare-mailer/         # WebアプリB（実行者：作成者／管理者）
│   ├── Code.gs               # メール送信Webhook・日次リマインダー
│   └── appsscript.json       # マニフェスト（最小権限スコープ）
└── templates/                # スプレッドシートのヘッダー見本
    ├── equipment_sheet_template.csv
    └── history_sheet_template.csv
```

---

## セットアップ手順

### 1. Google スプレッドシートの作成
1. 新規スプレッドシートを作成し、URLから **スプレッドシートID** を控えます。
2. `templates/equipment_sheet_template.csv` を参考に機材シートを作成します（既定のシート名プレフィックスは `機材リスト_L` / `機材リスト_S`。1行目はタイトル行、2行目がヘッダー行）。
3. 貸出履歴シートは、初回貸出時に `貸出履歴_YYYY`（例：`貸出履歴_2026`）として自動作成されます。手動で用意する場合は `templates/history_sheet_template.csv` のヘッダーを使用してください。

### 2. `toolshare-mailer`（メール送信・日次リマインダー）のデプロイ
1. Google Apps Script で新規プロジェクトを作成し、`toolshare-mailer/Code.gs` と `appsscript.json` を配置します。
2. 「プロジェクトの設定 > スクリプト プロパティ」に以下を設定します。
   - `SPREADSHEET_ID`：手順1のスプレッドシートID
3. 「デプロイ > 新しいデプロイ > ウェブアプリ」にて以下を設定し、発行された **ウェブアプリURL** を控えます。
   - 次のユーザーとして実行：**自分（管理者）**
   - アクセスできるユーザー：**組織内の全員（ドメイン内）**
4. 「トリガー」から `sendDailyReturnReminders` を時間主導型（例：毎日 午前9時〜10時）で登録します。

### 3. `toolshare-main`（メインWebアプリ）のデプロイ
1. Google Apps Script で別プロジェクトを作成し、`toolshare-main/` 内の4ファイルを配置します。
2. 高度なGoogleサービスから **People API（v1）** を有効化します（`appsscript.json` に記載済み）。
3. 「プロジェクトの設定 > スクリプト プロパティ」に以下を設定します。
   - `SPREADSHEET_ID`：手順1のスプレッドシートID
   - `MAILER_WEBHOOK_URL`：手順2で控えた `toolshare-mailer` のウェブアプリURL
   - `ALLOWED_DOMAIN`：許可する学内ドメイン（例：`@example.ac.jp`）
   - `ADMIN_EMAILS`：管理者のメールアドレス（カンマ区切りで複数指定可）
4. `terms.html` の大学名・窓口表記を導入組織に合わせて編集します。
5. 「デプロイ > 新しいデプロイ > ウェブアプリ」にて以下を設定し、発行されたURLを控えます。
   - 次のユーザーとして実行：**ウェブアプリにアクセスしているユーザー**
   - アクセスできるユーザー：**組織内の全員（ドメイン内）**

### 4. NFCタグ（／QRコード）の書き込み
- 各機材のID（例：`L1001`）をクエリに付与したURL
  ```text
  https://script.google.com/a/macros/<YOUR_DOMAIN>/s/<MAIN_DEPLOYMENT_ID>/exec?id=L1001
  ```
  を NDEF URI レコードとして NFCタグ（NTAG215等）に書き込み、機材・ケース・バッグへ貼付します。NFC非対応端末向けのフォールバックとして、同一URLのQRコード併用を推奨します。

---

## 修正・改善点（公開版）
- `getHolidays()` 内の日付フォーマット文字列を `'YYYY-MM-DD'`（週年）から `'yyyy-MM-dd'`（暦年）へ修正（年末の祝日が翌年扱いになる問題を解消）
- `calculateReturnDateFromPeriod()` 内の「1日」「1週間」判定を部分一致から完全一致へ変更（例：`11日` が `1日` として誤判定される問題を防止）
- デプロイURL・スプレッドシートID・ドメイン・管理者一覧をスクリプトプロパティ参照へ分離し、`index.html` 内の利用規約リンクを `doGet()` から動的に渡す構成へ整理
- 未使用の旧関数・重複OAuthスコープを削除し、最小権限構成へ整理

---

## セキュリティ上の留意点
- 現行設計では `toolshare-main` がアクセスユーザー権限でスプレッドシートへ読み書きするため、利用者にスプレッドシートの編集権限が必要となります。改ざん・誤削除リスクをさらに低減する場合は、書き込み処理も `toolshare-mailer` 側（管理者実行アプリ）へ集約する構成を検討してください。
- 実運用データ（貸出履歴CSV・機材表Excel等）や `.clasp.json` は絶対にリポジトリへコミットしないでください（`.gitignore` で除外設定済み）。

---

## ライセンス
[MIT License](LICENSE)
