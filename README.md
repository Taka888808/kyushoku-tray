# 今日の給食トレー — GitHub無料運用版

川崎市・広島県三原市・鹿児島県鹿児島市の公式給食資料を毎朝取得し、必要な料理写真だけOpenAI Image APIで生成して、GitHub Pagesへ自動公開する構成です。

## この版で無料になるもの

- Webサイト公開: GitHub Pages（公開リポジトリ）
- 毎朝の自動処理: GitHub Actionsの標準runner（公開リポジトリ）
- 生成画像・献立JSONの保存: GitHubリポジトリ
- HTTPS: GitHub Pages

※ OpenAI APIの画像生成利用料だけは別です。

## 節約の仕組み

画像は日付ごとに毎回生成しません。

`料理名 + 料理カテゴリ + 主な公式食材` から画像キーを作ります。

- 同じ料理・同じ主要食材 → 過去の画像を再利用
- 料理名または主要食材が変わる → 新しい写真を生成
- 食材情報が取れない料理 → 別都市の同名料理を安易に共用しない
- 牛乳など、実質同じものは再利用しやすい

生成済み写真は `site/images/dishes/` に保存されます。

## 毎朝の流れ

GitHub Actionsが日本時間5:30に自動実行します。

1. 3自治体の公式資料を取得
2. 地区・共同調理場・ブロックごとの当日献立を抽出
3. 食材・栄養・産地の公開情報を整理
4. 料理ごとに画像キーを計算
5. 過去画像がある料理はそのまま再利用
6. 初登場または材料が変わった料理だけOpenAI APIで写真生成
7. 透明背景画像を安全余白つきPNGへ整形
8. `site/data/YYYY-MM-DD/...json` を作成
9. 画像とデータをGitHubへ保存
10. GitHub Pagesを更新

## あなたが最初にすること

### 1. GitHubで公開リポジトリを作る

例: `kyushoku-tray`

公開（Public）で作成してください。

### 2. このフォルダの「中身」を全部アップロードする

GitHubのリポジトリ直下に以下が見える状態にします。

- `.github/`
- `site/`
- `scripts/`
- `pipeline.py`
- `requirements.txt`
- `README.md`

フォルダ全体をさらに1階層入れないでください。

### 3. GitHubにOpenAI APIキーをSecretとして登録する

GitHubリポジトリで:

`Settings` → `Secrets and variables` → `Actions` → `New repository secret`

Name:

`OPENAI_API_KEY`

Secret:

OpenAI Platformで作成したAPIキーを貼り付けます。

APIキーを `app.js` やHTMLやGitHubの通常ファイルへ直接書かないでください。

### 4. GitHub PagesをGitHub Actionsから公開する

GitHubリポジトリで:

`Settings` → `Pages`

Source / Build and deployment を **GitHub Actions** にします。

### 5. 最初の1回だけ手動実行する

GitHubリポジトリで:

`Actions` → `Daily school lunch update` → `Run workflow`

を押してください。

これで今日の献立取得・必要なAI写真生成・Pages公開を初回実行します。

### 6. 公開URLを開く

GitHub PagesのURLは通常:

`https://あなたのGitHub名.github.io/kyushoku-tray/`

です。

以後は毎朝5:30に自動更新されます。

## 手動でも更新できます

献立修正などですぐ更新したいときは、Actions画面で `Run workflow` を押せばその場で再実行できます。

## スマホ

サイトはレスポンシブ対応です。iPhone/Androidのブラウザで同じPages URLを開けます。

ホーム画面に追加すれば、アプリに近い感覚で利用できます。

## 栄養情報について

献立名をタップすると、自治体公式資料で確認できた範囲の:

- 使用食材
- 使用量
- 原産地
- エネルギー
- たんぱく質
- 脂質
- 炭水化物
- カルシウム
- マグネシウム
- 鉄
- 亜鉛
- 食物繊維
- ビタミン類
- 食塩相当量

などを表示します。

自治体が料理単位で公表していない値は推測せず、`未公表` または `献立全体の値` / `月平均値` と表示します。

## 大事な注意

- AI写真は「公式献立名・公式食材から生成したイメージ」で、学校で撮影した実物写真ではありません。
- アレルギー判断には使用しないでください。
- 自治体がPDF/Excelの形式を変更すると、抽出コードの調整が必要になることがあります。
- GitHub Actionsのスケジュールは、GitHub側の混雑により数分遅れて開始することがあります。
