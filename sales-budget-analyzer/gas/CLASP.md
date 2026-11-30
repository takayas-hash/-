# 貼り替えをなくす（clasp ＋ GitHub で自動反映）

設定が終わると、**ツールを更新したときの「Code.gs・index.html の貼り替え」と「デプロイ」が不要**になります。
GitHub の `sales-budget-analyzer/gas/` が更新されると、GitHub Actions（GitHub の自動実行）が Apps Script に反映し、今のウェブアプリ（URLはそのまま）を新しいバージョンにします。

```
Claude が更新 → GitHub に反映 → 自動で Apps Script に反映・デプロイ → ウェブアプリを開き直すだけ
```

最初の1回だけ、パソコンで次の設定をします（15分ほど）。**Apps Script のプロジェクトの持ち主（作った人）のアカウント**で行ってください。

---

## 手順1　Node.js を入れる（パソコンに1回だけ）
1. https://nodejs.org/ja を開き、**「LTS」** と書かれた方をダウンロードしてインストール（途中の設定はすべてそのまま「Next」）
2. 入ったか確認：スタートメニューで「cmd」と入力 →「コマンド プロンプト」を開き、次を入力して Enter
   ```
   node -v
   ```
   `v20.…` などの番号が出ればOK

## 手順2　Apps Script API をオンにする
1. https://script.google.com/home/usersettings を開く（会社のアカウントで）
2. 「Google Apps Script API」を **オン** にする

## 手順3　clasp を入れて、ログインする
コマンド プロンプトで1行ずつ入力して Enter：
```
npm install -g @google/clasp@2.4.2
```
```
clasp login
```
- ブラウザが開くので、会社のアカウントを選んで「許可」
- 「Logged in!」と出れば完了
- 「このアプリはブロックされています」と出たときは、会社の Google Workspace の管理者に「clasp（Google 公式の Apps Script ツール）を許可してほしい」と依頼してください

## 手順4　ログイン情報を GitHub に登録する（鍵と同じ扱い）
1. コマンド プロンプトで次を入力 → メモ帳でファイルが開く
   ```
   notepad %USERPROFILE%\.clasprc.json
   ```
2. 中身を**全部**選択（Ctrl+A）してコピー（Ctrl+C）
3. GitHub のリポジトリを開く → 上の **Settings** → 左の **Secrets and variables** → **Actions**
4. **Secrets** タブ →「**New repository secret**」
   - Name：`CLASPRC_JSON`
   - Secret：コピーした中身を貼り付け →「Add secret」

> この中身は「あなたのアカウントで Apps Script を更新できる鍵」です。チャット・メール・資料には貼らないでください。GitHub の Secret に入れたものは、登録した本人も含めて誰も見られません（使うだけ）。
> もし漏れたときは https://myaccount.google.com/permissions で「clasp」のアクセスを削除し、手順3からやり直します。

## 手順5　スクリプトIDとデプロイIDを登録する
同じ画面の **Variables** タブ →「**New repository variable**」で2つ追加：

| Name | Value（どこで見るか） |
|---|---|
| `SCRIPT_ID` | Apps Script のエディタ → 左の歯車「プロジェクトの設定」→「**スクリプト ID**」 |
| `DEPLOYMENT_ID` | 「デプロイ」→「デプロイを管理」→ 今のウェブアプリの「**デプロイ ID**」（ウェブアプリのURLの `/s/` と `/exec` の間の `AKfycb…` と同じ） |

## 手順6　試しに動かす
1. GitHub のリポジトリ → 上の **Actions** → 左の「**Apps Script に反映**」
2. 右の「**Run workflow**」→ ブランチに `claude/magical-hawking-8ubguu` を選んで「Run workflow」
3. 1〜2分で緑のチェックになれば成功。ウェブアプリを開き直して「版 …」が最新になっていれば完了

赤い×になったときは、その行をクリックすると理由が出ます（よくある理由は下）。

---

## 設定したあとの更新のしかた
- 何もしなくてOK。更新が GitHub に入ると自動で反映・デプロイされます（1〜2分）
- ウェブアプリを開いている人は、ページを再読み込みすると新しい版になります
- 手で反映したいときは、手順6の「Run workflow」を押す
- 自動反映の前に、`index.html` が最後まで入っているかを確認し、途中で切れていたら反映しません

## うまくいかないとき

| 表示 | 対処 |
|---|---|
| Secret CLASPRC_JSON がありません | 手順4をやり直す（Name の綴りを確認） |
| User has not enabled the Apps Script API | 手順2（Apps Script API をオン） |
| invalid_grant / 認証エラー | ログインの期限切れ。手順3の `clasp login` → 手順4で Secret を貼り直す |
| Requested entity was not found | `SCRIPT_ID` か `DEPLOYMENT_ID` の値が違う（手順5） |
| このアプリはブロックされています | 会社の管理者に clasp の許可を依頼 |

## しくみ（参考）
- `.github/workflows/deploy-gas.yml`：Apps Script のプロジェクトを取得（`appsscript.json` の設定＝実行ユーザー・公開範囲はそのまま）→ `Code.gs`・`index.html` だけ差し替えて `clasp push` → `clasp deploy -i デプロイID` で同じURLのまま新しいバージョンに
- スクリプト プロパティ（`ROOT_FOLDER_ID`・`CHAT_WEBHOOK_URL` など）やトリガーは変わりません
