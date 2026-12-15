BIP Auto CC (テスト用 Outlook アドイン) セットアップ手順

1. GitHub に新しいフォルダ「bip-cc」を作ってアップロードする
   【方法A】既存のリポジトリの中に「bip-cc」フォルダを新設する場合
   1) GitHub で既存のリポジトリを開く
   2) 画面上部の「Add file」＞「Upload files」をクリック
   3) この ZIP を展開して中にある「bip-cc」フォルダごとドラッグ＆ドロップ
   4) 画面下の「Commit changes」をクリック
      -> これで既存の雑多なファイルとは別に「bip-cc」フォルダが新しく作られます。
      ※ もしブラウザ上で1ファイルずつ作りたい場合は、「Add file」＞「Create new file」で
         ファイル名欄に「bip-cc/commands.html」のように「フォルダ名/ファイル名」と打つと
         フォルダが自動作成されます。

   【方法B】前のファイルを完全に分離したい場合（おすすめ）
   1) GitHub で新しいリポジトリ（例: outlook-bip-cc）を新規作成する
   2) 「Add file」＞「Upload files」で「bip-cc」フォルダをアップロードして Commit
   3) リポジトリの「Settings」＞「Pages」で Source を「Deploy from a branch」、
      Branch を「main」「/ (root)」にして Save し、表示される URL を控える

2. manifest.xml の URL を書き換える
   - 同梱の「manifest.xml」をメモ帳等で開き、次の2箇所を実際の URL に一括置換してください。
     (1) https://__GITHUB_PAGES_URL__
         -> GitHub Pages の公開ベースURL（末尾にスラッシュなし）
         例: https://taro-yamada.github.io/my-repo
         （ユーザーサイト直下なら https://taro-yamada.github.io）
     (2) https://__GITHUB_DOMAIN__
         -> ドメイン部分のみ（末尾にスラッシュなし）
         例: https://taro-yamada.github.io

   - GitHub Pages の反映（1〜2分）を待ってから、ブラウザで
     https://＜公開ベースURL＞/bip-cc/commands.html
     を開き、404 エラーにならないこと（真っ白なページが表示されること）を確認してください。

3. Outlook にテスト登録する
   - ブラウザで https://aka.ms/olksideload を開きます。
   - 「My add-ins」＞「Add a custom add-in」＞「Add from File...」をクリックし、
     書き換えた manifest.xml をアップロードします。

4. 動作確認
   - Outlook New で「新しいメール」「返信」「全員に返信」を開き、
     Cc 欄に「BIZINFO_PLATFORM <BIZINFO_PLATFORM@marubeni.com>」が自動で入り、
     「×」で手動削除できることを確認してください。
   - Classic Outlook でも同様に確認してください（反映まで数分〜最大24時間かかる場合があります）。

※ セキュリティ上の注意：
   無料の GitHub Pages はインターネット上に公開状態になります。
   社内メールアドレスをオープンに置くことが社内規定上NGの場合は、
   bip-cc/launchevent.js 冒頭の TARGET_CC_EMAIL をテスト用の別アドレスに書き換えてから
   GitHub へアップロードしてください。
