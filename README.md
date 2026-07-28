# EC注文・入金管理 GASプロジェクト

このリポジトリは、スプレッドシートに紐付いたGoogle Apps Script(GAS)のコードを管理します。
[clasp](https://github.com/google/clasp)(Google公式CLI)を使うことで、Apps Scriptエディタへの手作業コピペをやめて `clasp push` だけでコードを反映できます。

## ファイル構成

- `src/Code.js` … GAS本体のコード(実体は `.gs` としてApps Scriptに反映されます)
- `src/appsscript.json` … GASのマニフェスト(タイムゾーン等)
- `.clasp.json` … どのApps Scriptプロジェクトに push するかの設定(`scriptId` を要設定)

## 初回セットアップ(最初の1回だけ)

1. Node.js をインストール(未インストールの場合)
2. clasp をインストール
   ```
   npm install
   ```
3. Googleアカウントでログイン(ブラウザが開きます)
   ```
   npm run login
   ```
4. スプレッドシートに紐付いたスクリプトIDを確認
   - 対象スプレッドシートを開く → 「拡張機能」→「Apps Script」
   - Apps Scriptエディタの左メニュー「プロジェクトの設定」(歯車アイコン)→「スクリプト ID」をコピー
5. `.clasp.json` の `scriptId` を、コピーしたIDに書き換える
   ```json
   {
     "scriptId": "コピーしたスクリプトID",
     "rootDir": "src"
   }
   ```

## 日常の使い方

1. Claudeとのチャットでこのリポジトリの `src/Code.js` を修正する
2. 修正内容を確認したら、下記コマンドで即座にスプレッドシート側のスクリプトへ反映
   ```
   npm run push
   ```
   (これで手動コピペは不要になります)
3. 反映結果をブラウザで確認したい場合
   ```
   npm run open
   ```

## 注意

- `clasp push` はApps Script側の内容をこのリポジトリの `src/` の内容で**上書き**します。
  Apps Scriptエディタ上で直接編集した内容がある場合は、先に `npm run pull` で取り込んでからコミットしてください。
- ログイン情報(`.clasprc.json`)は個人の認証情報なのでコミットしないでください(`.gitignore` 済み)。
