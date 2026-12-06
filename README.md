# pitch-deck

手元の資料から、日本語のピッチデッキを Google スライドに作るための [Claude Code](https://claude.com/claude-code) 用スキルです。

スライドには絵・数字・一言だけを置き、説明は話し言葉の台本(スピーカーノート)に回します。Y Combinator 式の「1 枚 1 メッセージ」を、日本語のピッチで浮かない言い方に合わせてあります。

A Claude Code skill that turns your source material into a Japanese pitch deck in Google Slides: one message per slide, with the spoken script in the speaker notes.

## できること

- 設計書・既存スライド・議事録を読んで、Why → How → What → お願い の構成に組み直す
- スライドの言葉を 10 字前後に削り、説明を「です・ます」の台本に移す
- JSON(spec)から、編集できる pptx を組み立てる
- 組み立てのたびに、文字のはみ出し・文字の多さ・台本の抜けを点検し、台本の所要時間を出す
- pptx を Google スライドにまとめて取り込む(台本と非表示の設定は引き継がれる)

## 入れ方

```bash
git clone https://github.com/INNOVATION-TRIGGER-LAB/pitch-deck-skill.git ~/.claude/skills/pitch-deck
```

必要なもの:

- Claude Code
- [uv](https://docs.astral.sh/uv/)(スクリプトの実行に使う。python-pptx と Pillow は自動で入る)
- Google スライドへの取り込みまで任せる場合は、Claude の Chrome 拡張

## 使い方

Claude Code で、資料を渡して頼みます。

```text
この設計書と前回の発表スライドを、5 分のピッチにして
```

既にあるデッキの直しにも使えます(「文字が多い」「台本を 3 分に収めて」「Appendix を足して」)。

## スクリプトだけ使う

```bash
uv run scripts/build_deck.py examples/sample/deck.json
```

`examples/sample/out/sample.pptx` ができ、スライドの一覧、1 枚ごとの秒数、台本の合計時間、直したほうがよい所が出ます。`--check` を付けると pptx を書かずに点検だけします。

spec の書き方は [SKILL.md](SKILL.md) の「spec の書き方」にあります。見本の題材と数字は架空のものです。

## 中身

| ファイル | 内容 |
| --- | --- |
| [SKILL.md](SKILL.md) | 手順と spec の書き方 |
| [references/pitch-principles.md](references/pitch-principles.md) | 構成の型、時間と枚数、スライドの言葉と台本の言葉、正確さ |
| [references/google-slides-import.md](references/google-slides-import.md) | pptx を Google スライドに取り込む手順 |
| [scripts/build_deck.py](scripts/build_deck.py) | spec から pptx を組み立てて点検する |

## 参考にしたもの

- 田所雅之「ピッチの極意」
- Y Combinator の種まき段階のピッチデッキの型

## ライセンス

MIT
