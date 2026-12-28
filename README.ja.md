# RePartsKit

**画像を、あとから直せるパワポに。** タイトルは文字として、矢印は図形として、表はセルとして編集できます。スキャンした文書からWordを作ったり、表の画像を集計できるExcelにしたりすることもできます。

[ダウンロード](https://github.com/sscramer/-RePartsKit/archive/refs/heads/main.zip) ・ [エージェント用スキル](skills/repartskit/SKILL.md) ・ [JSON仕様](skills/repartskit/references/map.md) ・ [English / API](README.md)

![架空のワークショップの案内。3段階の工程と申込者数の表](examples/workshop.png)

## まずは見本を変換する

1. ZIPを展開し、フォルダ構成を保ったまま `index.html` をEdgeなどで開きます。
2. 「見本で試す」を押すと、見本画像と読み取り結果が入ります。AIへの送信は不要です。
3. PowerPointを選び「JSONを読み込んで保存」を押します。見出しを書き換えたり、矢印を動かしたりできます。
4. Excelに切り替え、もう一度保存します。申込者数の列で `=SUM(C2:C4)` を計算すると合計は156です。

## 自分の画像を使う

PNG・JPEG・WebPを開き、保存形式を選択します。「指示文をコピー」を押して、画像を読めるAIのチャットに元画像と指示文を渡します。返ってきたJSONを貼り付けます。続きがある場合は、表示された次の指示文を同じ会話に渡してください。

この画面はローカルで変換します。AIに渡す内容は送信先のサービスで処理されます。共有が許可された資料だけを使ってください。読み取り結果にも原文が残ります。

## AIエージェントに任せる

`skills/repartskit` フォルダを、中のスクリプトと資料を含めてエージェントが読み込む場所にコピーします。プロジェクト単位の配置例は `.agents/skills/repartskit/SKILL.md` または `.claude/skills/repartskit/SKILL.md` です。画像を読めるモデル、ローカルファイルの操作権限、Node.js 22.15以上が必要です。スキル単体で使う場合は、コピー先の `repartskit` フォルダで一度 `npm install --prefix scripts --ignore-scripts` を実行します。

> repartskitを使い、添付画像を編集可能なPowerPointにしてください。表は表として残し、ロゴだけ画像で切り出してください。元画像と照合し、読み取りに自信がない箇所を教えてください。

スキルには変換スクリプトを同梱しています。利用者がプロンプトやJSONを往復させる必要はありません。コード実行に対応しないチャットの場合はブラウザ画面を使います。

## コマンドから使う

展開したフォルダで実行します。Node.jsでは画像を読み込むために `@napi-rs/canvas`（MIT）を使います。ブラウザではインストール不要です。既存ファイルは上書きしません。

```sh
npm install --ignore-scripts
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out slide.pptx
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out document.docx
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out table.xlsx
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out table.csv
```

| やりたいこと | 指定 |
| --- | --- |
| 図形と文字を個別に動かす | PPTXで `--no-group` |
| 原稿の配置を優先する | DOCXで `--fixed`。標準では本文の編集を優先 |
| 番号をすべて文字列にする | XLSXで `--text-only` |
| 写真やロゴを切り出す | `[visual]` 領域を指定し `--image source.png` を追加 |
| 複数の表を取り出す | XLSXは表ごとに別シート。CSVは1表のみ |
| 図版の文字を消さずに切り抜く | `--keep-pixels`（二重写りの補正をオフ） |
| タイトルの字形をそのまま残す | `--artwork 48,54,830,56`（左、上、幅、高さ。元画像のピクセル単位） |
| 似た文字サイズをそろえる | `--uniform` |
| 図形の互換性を優先する | `--compat` |
| 囲みや破線枠を追加検出する | `--cards`、`--frames` |
| 罫線や文字位置から表を検出する | `--detect-table lines`、`--detect-table text` |

## 元画像を使った補正

ブラウザでは、選んだ画像をそのまま補正に使います。コマンドでも `--image` で元画像を渡してください。文字の大きさや色、表の罫線、図版に重なった文字を元画像と照らし合わせます。画像が手元にない場合は、基本形式のJSONだけでも変換できます。

図版は既定で切り抜いた範囲を保存します。PowerPointで後からトリミング範囲を広げたい場合は `--margin 15` などで余白を指定できます。`--margin full` を選ぶと、見えない範囲も含む元画像全体がファイルに残ります。

## 対応範囲

1ファイルにつき元画像1枚です。PDFは対象ページを画像として書き出してから使います。画像はPNG・JPEG・WebPに対応します。

文字・表・座標の読み取りは利用するAIに依存します。フォントや重なりは表示環境でも変わります。固有名詞・数値と図形の配置をご確認ください。図版として切り出した範囲の文字は画像のままです。

ソフトウェアと架空の見本は[MITライセンス](LICENSE)です。
