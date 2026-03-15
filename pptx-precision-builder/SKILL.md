---
name: pptx-precision-builder
description: 完成系PDFを主軸に、JSONデータとデザインPDFの3入力から精密なPPTXスライドを構築するスキル。完成系PDFの各ページを背景画像にし、JSONのテキスト要素を座標指定で透明テキストボックスとして配置し、デザインPDFからロゴ・図形を個別抽出して配置する。完成系PDFとの比較でconfidenceベースの位置補正を行う。ユーザーが「精密スライド作成」と言った場合にトリガーする。
---

# PPTX Precision Builder（精密スライド構築スキル）

## 1. 概要

完成系PDFを主軸に、3つの入力データからPPTXスライドを精密に構築するスキル。
レイアウト自動判別は行わず、**座標ベースの忠実な再現**に特化する。

### 必ず最初に読むこと

このスキルを使う前に、**必ず** `/mnt/skills/public/pptx/SKILL.md` と `/mnt/skills/public/pptx/pptxgenjs.md` を読むこと。PptxGenJSの基本構文・QA手順・Common Pitfallsはそちらに記載。このスキルはそれらを**補完する**精密配置特化レイヤーである。

---

## 2. 入力仕様（3入力・完成系PDF主軸）

| 入力 | 役割 | 優先度 |
|---|---|---|
| 完成系PDF | 背景画像のメインソース＋位置検証の基準 | **主軸** |
| JSONデータ | テキスト内容＋座標＋スタイル＋confidence | **テキスト絶対優先** |
| デザインPDF | ロゴ・図形の個別抽出元（補助） | 補助 |

### 2-1. 完成系PDF

デザイン＋テキストが正しく配置された「正解データ」。

- 各ページを画像化してスライド背景に設定
- 位置検証・座標補正の基準として使用
- **テキスト内容の読み取りには使用しない**（JSONを絶対優先）

### 2-2. JSONデータ

テキスト要素の座標・スタイル・confidence情報。

```json
{
  "metadata": {
    "title": "プレゼンテーション名",
    "coordinateUnit": "pt"
  },
  "slides": [
    {
      "pageNumber": 1,
      "elements": [
        {
          "id": "elem_001",
          "text": "タイトルテキスト",
          "x": 100,
          "y": 50,
          "width": 600,
          "height": 80,
          "fontSize": 32,
          "color": "333333",
          "bold": true,
          "italic": false,
          "underline": false,
          "align": "left",
          "valign": "top",
          "confidence": "high",
          "rotate": 0,
          "lineSpacing": 1.2
        }
      ]
    }
  ]
}
```

#### JSONフィールド定義

| フィールド | 型 | 必須 | デフォルト | 説明 |
|---|---|---|---|---|
| id | string | - | - | 要素の一意識別子（トラッキング用） |
| text | string | **必須** | - | テキスト内容（**絶対優先**） |
| x | number | **必須** | - | 左端座標（pt） |
| y | number | **必須** | - | 上端座標（pt） |
| width | number | **必須** | - | テキストボックス幅（pt） |
| height | number | **必須** | - | テキストボックス高さ（pt） |
| fontSize | number | - | 20 | フォントサイズ（pt） |
| color | string | - | "333333" | 6桁hex（#なし） |
| bold | boolean | - | false | 太字 |
| italic | boolean | - | false | 斜体 |
| underline | boolean | - | false | 下線 |
| align | string | - | "left" | 水平揃え: left / center / right |
| valign | string | - | "top" | 垂直揃え: top / middle / bottom |
| confidence | string | - | "high" | 座標信頼度: high / medium / low |
| rotate | number | - | 0 | 回転角度（度） |
| lineSpacing | number | - | - | 行間倍率 |

### 2-3. デザインPDF

背景・図形・色の参照用。AI処理で生成されるため品質にばらつきがある場合あり。

- ロゴ・図形を個別抽出するための補助ソース
- 完成系PDFの品質が十分な場合、デザインPDFは省略可能

---

## 3. 処理パイプライン

### Step 0: NotebookLMウォーターマークの除去

完成系PDF・デザインPDFの右下にNotebookLMのウォーターマーク（透かし）が入っている場合がある。背景画像化する前に**必ず除去**すること。

```bash
# 画像化後にImageMagickで右下を白で塗りつぶす例
convert completion-page-1.jpg -fill white -draw "rectangle 2200,2900 2480,2960" completion-page-1.jpg

# または Python (Pillow) で除去
python3 -c "
from PIL import Image, ImageDraw
img = Image.open('completion-page-1.jpg')
draw = ImageDraw.Draw(img)
w, h = img.size
draw.rectangle([w-300, h-60, w, h], fill='white')
img.save('completion-page-1.jpg')
"
```

**注意:**
- ウォーターマークの正確な位置・サイズはPDFごとに異なる場合がある。画像化後に目視で確認し、塗りつぶし座標を調整すること
- 完成系PDF・デザインPDFの**両方**に対して実行すること
- 除去し忘れるとスライド背景にNotebookLMロゴが残ってしまう

### Step 1: 完成系PDFから背景画像を生成

```bash
pdftoppm -jpeg -r 300 completion.pdf completion-page
```

各ページ画像（ウォーターマーク除去済み）をスライド背景に設定する。

```javascript
const fs = require("fs");
const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.defineLayout({ name: "CUSTOM_16x9", width: 13.33, height: 7.5 });
pres.layout = "CUSTOM_16x9";

const slide = pres.addSlide();
const imgData = fs.readFileSync("completion-page-1.jpg");
const base64 = "image/jpeg;base64," + imgData.toString("base64");
slide.background = { data: base64 };
```

### Step 2: デザインPDFからロゴ・図形を個別抽出

```bash
pdfimages -j design.pdf design-img
pdftocairo -svg design.pdf design-vector
```

抽出した画像をスライド上に個別配置する。

```javascript
const logoData = fs.readFileSync("design-img-000.jpg");
const logoBase64 = "image/jpeg;base64," + logoData.toString("base64");
slide.addImage({
  data: logoBase64,
  x: ptToInch(logoX),
  y: ptToInch(logoY),
  w: ptToInch(logoW),
  h: ptToInch(logoH),
});
```

### Step 3: JSONのテキストを透明テキストボックスとして配置

```javascript
function ptToInch(pt) { return pt / 72; }

jsonData.slides[0].elements.forEach(el => {
  slide.addText(el.text, {
    x: ptToInch(el.x),
    y: ptToInch(el.y),
    w: ptToInch(el.width),
    h: ptToInch(el.height),
    fontSize: el.fontSize || 20,
    fontFace: "Meiryo UI",
    color: el.color || "333333",
    bold: el.bold || false,
    italic: el.italic || false,
    underline: el.underline ? { style: "sng" } : false,
    align: el.align || "left",
    valign: el.valign || "top",
    fill: { type: "none" },
    line: { type: "none" },
    margin: 0,
    rotate: el.rotate || 0,
    lineSpacingMultiple: el.lineSpacing || undefined,
  });
});
```

**重要:** テキスト内容はJSONを**絶対優先**すること。完成系PDFから読み取った文字で上書きしてはならない。

### Step 4: 完成系PDFで差分チェック・補正

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
pdftoppm -jpeg -r 150 output.pdf generated-slide
```

---

## 4. 信頼度ベース位置補正ルール

### 補正ルール決定マトリクス

| 状況 | 対応 |
|---|---|
| confidence: "high" で位置が合っている | **そのまま使用** |
| confidence: "medium/low" で明らかにズレている | **完成系PDFを優先して座標補正** |
| confidence: "high" でもズレている | **完成系PDFを優先して座標補正** |
| テキスト内容が完成系PDFと違う | **JSONを優先・完成系PDFは無視** |

### 核心原則

テキスト内容 → 常にJSON絶対優先（上書き禁止）
座標位置   → 完成系PDFとの比較で補正可能

### 補正の手順

1. Step 3で配置したPPTXをPDF化→画像化
2. 完成系PDFの画像と1スライドずつ並べて比較
3. テキストボックスの位置がズレている要素を特定
4. ズレている要素のx, y, width, heightを完成系PDFの位置に合わせて調整
5. 再度PPTXを生成して確認

---

## 5. テキストボックス仕様

すべてのテキストボックスに以下のプロパティを**必ず**設定する。

```javascript
{
  fill: { type: "none" },      // 透明背景（必須）
  line: { type: "none" },      // 枠線なし（必須）
  fontFace: "Meiryo UI",       // 日本語フォント（省略禁止）
  margin: 0,                   // 精密配置（必須）
}
```

### スライドサイズ

```javascript
pres.defineLayout({ name: "CUSTOM_16x9", width: 13.33, height: 7.5 });
pres.layout = "CUSTOM_16x9";
```

### 座標換算

```javascript
// inch = pt / 72
function ptToInch(pt) { return pt / 72; }
```

---

## 6. QA手順（毎回必ず実行）

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```

### チェックリスト

- フォントサイズがJSON指定通りか
- 日本語が豆腐（文字化け）していないか
- テキストがテキストボックスからはみ出していないか
- テキスト内容がJSON通りか（完成系PDFと異なっていても可）
- 座標が完成系PDFと一致しているか（confidence補正後）
- ロゴ・図形がデザインPDF通りに配置されているか
- NotebookLMウォーターマークが除去されているか（右下を確認）

---

## 7. 出力ルール

- **実行可能なNode.jsコードのみ出力**
- コード外の説明は最小限
- スライドごとにコメントで区切る: // ===== Page N =====

出力先: /mnt/user-data/outputs/

---

## 8. 禁止事項

1. **JSONにない要素の追加** — JSONに定義されていないテキストや図形を勝手に追加してはならない
2. **完成系PDFのテキストでJSONを上書き** — テキスト内容は常にJSON絶対優先
3. **根拠のない座標の勝手な調整** — 完成系PDFとの比較に基づかない座標変更は禁止

---

## 9. 完全コードテンプレート

```javascript
// ===== PPTX Precision Builder =====
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");

function ptToInch(pt) { return pt / 72; }

const jsonData = JSON.parse(fs.readFileSync("data.json", "utf-8"));

const pres = new pptxgen();
pres.defineLayout({ name: "CUSTOM_16x9", width: 13.33, height: 7.5 });
pres.layout = "CUSTOM_16x9";

// ===== Page 1 =====
const slide1 = pres.addSlide();

const bgData1 = fs.readFileSync("completion-page-1.jpg");
slide1.background = { data: "image/jpeg;base64," + bgData1.toString("base64") };

jsonData.slides[0].elements.forEach(el => {
  slide1.addText(el.text, {
    x: ptToInch(el.x),
    y: ptToInch(el.y),
    w: ptToInch(el.width),
    h: ptToInch(el.height),
    fontSize: el.fontSize || 20,
    fontFace: "Meiryo UI",
    color: el.color || "333333",
    bold: el.bold || false,
    italic: el.italic || false,
    underline: el.underline ? { style: "sng" } : false,
    align: el.align || "left",
    valign: el.valign || "top",
    fill: { type: "none" },
    line: { type: "none" },
    margin: 0,
    rotate: el.rotate || 0,
  });
});

// ===== Page 2 =====
// ... 同様のパターンで繰り返し ...

pres.writeFile({ fileName: "output.pptx" })
  .then(() => console.log("Created: output.pptx"));
```

---

## 10. PptxGenJS 必須ルール

1. 色コードに # をつけない — "333333" が正しい
2. 全テキストで fontFace: "Meiryo UI" を明示 — 省略禁止
3. オプションオブジェクトの使い回し禁止 — 毎回新規生成
4. Unicode弾丸禁止 → bullet: true を使用
5. 8桁hexカラー禁止 → opacity で指定
6. fontSize はpt単位
7. margin: 0 を透明テキストボックスでは必ず設定

---

## 11. ワークフロー全体図

1. 3つの入力を受け取る
   - 完成系PDF（主軸）
   - JSONデータ（テキスト絶対優先）
   - デザインPDF（ロゴ・図形抽出用・補助）

2. PDFを画像化
   - pdftoppm -jpeg -r 300 completion.pdf completion-page
   - pdftoppm -jpeg -r 300 design.pdf design-page（必要に応じて）

3. NotebookLMウォーターマーク除去
   - 完成系PDF・デザインPDF両方の右下を白塗りつぶし
   - 除去漏れがないか目視確認

4. デザインPDFからロゴ・図形を個別抽出（必要な場合）
   - pdfimages -j design.pdf design-img
   - pdftocairo -svg design.pdf design-vector

5. 第1段階: PPTX生成
   - 完成系PDF画像（ウォーターマーク除去済み）を背景に設定
   - ロゴ・図形を個別配置
   - JSONテキストを透明テキストボックスで配置
   → QA実行

6. 第2段階: 差分チェック＋補正
   - 生成PPTXをPDF化→画像化
   - 完成系PDFの画像と並べて比較
   - confidenceベースで座標補正
   → QA実行

7. /mnt/user-data/outputs/ に出力
