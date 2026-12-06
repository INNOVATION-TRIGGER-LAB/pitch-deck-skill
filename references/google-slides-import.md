# pptx を Google スライドに取り込む

Chrome の拡張(`mcp__claude-in-chrome__*`)で行う。1 枚ずつ画面で作るより、pptx をまとめて取り込むほうが速くて正確。スピーカーノート、非表示の設定、Noto Sans JP はそのまま引き継がれる。

## 新しいデッキに入れる、または空のデッキに入れる

1. 作成先のデッキを開く。
2. 「ファイル → スライドをインポート」を開く。メニューを開いた直後に座標で押すと、隣の「開く」に当たることがある。`find` でメニュー項目の ref を取って押す。
3. 「アップロード」タブを開く。
4. このダイアログは `docs.google.com/picker/` の iframe で、親ページと同じオリジンなので中を操作できる。中に `input[type=file]` が 1 つある。次の順で pptx を渡す。
   - 親ページに自前の file input を足す(`aria-label` を付けておく)。
   - `find` でその ref を取り、`file_upload` に pptx のパスを渡す。
   - JS で、iframe 側の `File` と `DataTransfer` に載せ替えて、iframe の input に入れ、`change` を dispatch する。

   ```js
   const source = document.getElementById("claude-pptx-input");
   const frame = [...document.querySelectorAll("iframe")].find((f) =>
     (f.src || "").includes("/picker/"),
   );
   const input = frame.contentDocument.querySelector("input[type=file]");
   const W = frame.contentWindow;
   const file = new W.File([source.files[0]], "pitch.pptx", {
     type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
   });
   const transfer = new W.DataTransfer();
   transfer.items.add(file);
   input.files = transfer.files;
   input.dispatchEvent(new W.Event("change", { bubbles: true }));
   source.remove();
   ```

5. スライドの選択画面が出たら「すべて選択」を押し、枚数が合っているのを見てから「スライドをインポート」。「元のテーマを維持する」はオンのまま。
6. 最初からあった空のスライドを消す。

`file_upload` は 1 回 10 MB まで。スクリプトは画像を縮めるので、ふつうは 5 MB 前後に収まる。

## 既にあるスライドを入れ替える

1. 入れ替える前に、Drive のコネクタで `modifiedTime` を見る。自分が最後に触った時刻より新しければ、他の人が編集している。何が変わったかを読んで、ユーザーに確かめる。
2. フィルムストリップで最後のスライドを選んでから取り込む(サムネイルを押して `End`)。新しいスライドは選んだスライドの後ろに入る。
3. 古いスライドを消す。サムネイルを押して `Home`、`shift+Down` を「古い枚数 − 1」回。選択が古い最後のスライドで止まっているのを画面で見てから `Delete`。
4. 一覧表示で、枚数と 1 枚目が新しい版になっているのを確かめる。

## 知っておくこと

- アップロードした pptx は、そのデッキを開いているアカウントのマイドライブに残る。報告で伝える。
- Drive のコネクタでアップロードした pptx は、コネクタのアカウントの Drive に入る。作成先のデッキが別のアカウントで開く場合、取り込み元の一覧には出てこない。上の「アップロード」経由なら共有設定を触らずに済む。
- 手元に LibreOffice が無いと pptx を画像にできない。見た目は取り込んだあとの画面で確かめる。取り込む前に見たいときは、Drive のコネクタで pptx をアップロードして変換されたものを開き、見終わったらゴミ箱に入れる。
- 取り込み後に文字を直すとき、`cmd+a` のあとに入力しても置き換わらず、先頭に小さい字で入ることがあった。文字を消すだけなら、テキストに入って `cmd+Up` で先頭へ行き、`Delete` を回数指定で押すのが確実。打ち直しが要る直しは `deck.json` を直して入れ替える。
- 一覧表示のボタンは左下にある。アカウントによって位置が少し違うので、効かなければフィルムストリップを `Down` で送って見る。
- 表示が終わったら、自分で開いたタブを閉じる。
