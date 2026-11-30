# Excel Graph Studio — ローカルサーバー不要の運用

この版は、Excel Graph Studio本体を静的WebサイトとしてHTTPSで公開し、Office Add-inからそのURLを読む構成です。
Node.js / Express / `npm start` は本番利用には不要です。

## 重要

Office Add-inは `index.html` を `file://` で直接開くだけでは動かせません。Office側から到達できるHTTPSのWeb URLが必要です。
そのため「自分のPCでローカルサーバーを起動しない」は実現できますが、「Web上のホスティング自体を一切使わない」はOffice Add-in方式ではできません。

## 公開手順

1. このフォルダを静的Webホスティングへアップロードします。
2. `index.html` がHTTPS URLで開けることを確認します。
3. `office-addin/manifest.production.template.xml` をコピーして `manifest.production.xml` を作ります。
4. `YOUR-DOMAIN.example` を実際のHTTPSドメインへ一括置換します。
5. `manifest.production.xml` をWord / PowerPointへサイドロード、または管理者による組織展開に使用します。

## 静的ホスティングで必要なファイル

プロジェクト内の以下をそのまま公開すれば動作する構成です。

- `index.html`
- `styles.css`
- `src/`
- `office-addin/`

`package.json` と `tools/dev-server.js` はローカル開発用で、本番公開には不要です。

## Office側の操作

### PowerPoint

1. ホームから「グラフ編集」を開く。
2. Excel Graph Studioでグラフを作る。
3. 「Officeに新規挿入」で現在のスライドへグラフを挿入。
4. 挿入したグラフを選択してTask Paneを開く。
5. グラフを編集し、「選択グラフを更新」を押す。

### Word

1. 「グラフ編集」を開く。
2. 「Officeに新規挿入」で文書末尾へグラフを挿入。
3. Excel Graph Studioで編集し、「選択グラフを更新」を押す。

## 開発時だけローカルサーバーを使う場合

既存の `manifest.xml` と `npm start` は残してあります。これは開発・動作確認用です。
本番では `manifest.production.xml` とHTTPSホスティングを使用してください。

## GitHub Pagesを使う場合

このプロジェクトには `.github/workflows/pages.yml` と `GITHUB-PAGES-SETUP.md` を同梱しています。GitHub Pagesを使えば、利用時に自分のPCでNode.js/Expressを起動する必要はありません。
