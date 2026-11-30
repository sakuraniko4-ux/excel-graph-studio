# GitHub Pagesで公開する手順

このプロジェクトは静的HTML/CSS/JavaScriptなので、GitHub Pagesに置けばPC側でNode.jsやローカルサーバーを起動せずに利用できます。

## 1. GitHubにリポジトリを作る

GitHubで新しいリポジトリを作成し、このプロジェクトのファイルをアップロードします。

例:

`excel-graph-studio`

## 2. GitHub Pagesを有効化

リポジトリの `Settings` → `Pages` を開きます。

`Build and deployment` → `Source` を `GitHub Actions` にします。

このプロジェクトには `.github/workflows/pages.yml` を同梱しているので、mainブランチへpushすると自動公開されます。

## 3. 公開URLを確認

通常、プロジェクトサイトのURLは次の形式です。

`https://GitHubユーザー名.github.io/リポジトリ名/`

## 4. Office Add-in用manifestを作る

公開URLが例えば

`https://example.github.io/excel-graph-studio/`

だった場合、プロジェクトのルートで次を実行します。

`node tools/make-production-manifest.js https://example.github.io/excel-graph-studio/`

すると

`office-addin/manifest.production.xml`

が生成されます。

このmanifestのURLは公開したGitHub PagesのHTTPS URLを使用します。

## 5. Word / PowerPointに追加

Officeの「ホーム」→「アドイン」から自分のアドインを追加します。

Web版Officeでは「アドインをアップロード」からmanifest XMLを指定できます。

## 注意

GitHub Pagesのサイトはインターネット上からアクセス可能です。リポジトリや公開ファイルに個人情報・秘密情報を入れないでください。

Office Add-inは `file://` でindex.htmlを直接開く方式ではなく、Web上のHTTPS URLから読み込む必要があります。
