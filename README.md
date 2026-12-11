# マストカウンター（自動更新版）

OneDrive上のExcel「マストカウンター」を1時間ごとに読み込み、内容が変わっていたときだけ、スマホ向けのページを作り直して GitHub Pages で公開します。

## 最初の設定

### 1. Excelの「表示のみ」リンクを作る（OneDrive）
1. OneDriveでExcelファイルを選び、「共有」を開く
2. リンクの設定で「リンクを知っていれば誰でも」と「表示可能（編集不可）」を選ぶ
3. リンクをコピーする

※ 今チームで使っている「編集できるリンク」は使わないでください。別に作った表示のみのリンクを使います。

### 2. リポジトリを作る（GitHub）
1. GitHubにサインインし、右上の「＋」→「New repository」
2. Repository name に `mustcounter` と入力（公開URLの一部になります）
3. 「Public」を選んで「Create repository」

### 3. ファイルを置く
1. 作成直後の画面で「uploading an existing file」を押す
2. このフォルダの中身（`.github` `assets` `template` `build.py` `.gitignore` `README.md`）をすべてドラッグして「Commit changes」
3. 一覧に `.github/workflows/update.yml` があるか確認
   - Macでは `.github` フォルダが隠れて見えないことがあります。Finderで「command＋shift＋.（ピリオド）」を押すと表示されます
   - それでも置けない場合は「Add file」→「Create new file」で名前を `.github/workflows/update.yml` にし、同じ名前のファイルの中身を貼り付けて保存

### 4. 共有リンクを登録する
1. リポジトリの「Settings」→「Secrets and variables」→「Actions」
2. 「New repository secret」を押し、Name に `EXCEL_URL`、Secret に手順1のリンクを貼り付けて「Add secret」

（ここに入れたリンクは外から見えません）

### 5. 公開の設定
「Settings」→「Pages」→「Build and deployment」の Source を「GitHub Actions」にする

### 6. 1回目を動かす
1. 「Actions」タブ → 左の「マストカウンター更新」
2. 「Run workflow」→「データが変わっていなくても公開し直す」にチェック →「Run workflow」
3. 1〜2分で緑のチェックが付けば完了。ページは `https://（GitHubのユーザー名）.github.io/mustcounter/`
4. 赤い×が付いたら、その実行を開いてエラーの表示をコピーし、Claudeに送ってください

## ふだんの動き
- 1時間ごとにExcelを確認し、中身が変わっていたときだけページを作り直します
- すぐに反映したいときは「Actions」→「マストカウンター更新」→「Run workflow」
- 読み取りに失敗したとき（Excelの見出しの名前や並びを大きく変えた場合など）は、ページは前の状態のまま残ります
- 60日間リポジトリに動きがない（＝Excelの中身が変わらない）と、GitHubの決まりで自動実行が止まります。「Actions」タブで「Enable workflow」を押すと再開します

## 中身
- `build.py` … Excelの取得・読み取り・ページ作成
- `template/index.html` … ページのひな形（`__DATA__` の位置にデータが入ります）
- `assets/` … アプリのアイコン
- `.github/workflows/update.yml` … 1時間ごとの自動実行と公開
- `last-hash.txt` … 最後に公開したデータの指紋（自動で作られます）
