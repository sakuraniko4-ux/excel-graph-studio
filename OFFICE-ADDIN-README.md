# Excel Graph Studio — Office Add-in

Word / PowerPointのTask PaneからExcel Graph Studioを開き、グラフを作成・編集できます。

## この版の変更点

- 本番利用ではローカルNode.jsサーバー不要。
- `index.html` / `styles.css` / `src/` / `office-addin/` をHTTPSの静的Webホスティングへ配置可能。
- `office-addin/manifest.production.template.xml` を本番用マニフェストの雛形として追加。
- 通常のブラウザ版Excel Graph Studioもそのまま利用可能。
- Office内では「Officeに新規挿入」「選択グラフを更新」を利用可能。

## 本番構成

```text
HTTPS静的Webホスティング
└─ Excel Graph Studio
   ├─ index.html
   ├─ styles.css
   ├─ src/
   └─ office-addin/

Word / PowerPoint
└─ Office Add-in manifest
   └─ https://あなたのドメイン/index.html
```

Office Add-inはWebページを読み込む仕組みなので、Officeから到達できるHTTPS URLが必要です。PC上でNode.jsのローカルサーバーを起動する必要はありません。

## 本番用マニフェスト

`office-addin/manifest.production.template.xml` の `YOUR-DOMAIN.example` を実際のHTTPSドメインに置換してください。

例:

```text
https://your-domain.example/index.html
```

同じドメインを `AppDomains`、画像URL、Task Pane URL、Function File URLにも使用します。

## ローカル開発

開発用には従来どおり `manifest.xml` と `npm start` を使用できます。

```bash
npm install
npm start
```

開発用URL:

```text
https://localhost:3000/index.html
```

## 注意

PowerPointの画像更新はOffice.jsのPowerPoint APIを利用します。画像をOfficeオブジェクトへ保存するとき、Excel Graph Studioのプロジェクト状態をalt-textへJSONとして保存します。これによりTask Paneを再度開いたときに編集対象を識別できます。
