---
description: 記事からプレゼンテーションPPTXを生成
---

# プレゼンテーションPPTX生成

以下の記事の内容を分析し、プレゼンテーション用スライドを生成してください。

## 処理フロー
1. 記事からHTMLスライドを生成
2. HTMLを `/home/chiba2024/claude-code-lab/my-marketplace/plugins/presentation/output.html` に保存
3. `python3 /home/chiba2024/claude-code-lab/my-marketplace/plugins/presentation/html_to_pptx.py output.html output.pptx` を実行してPPTXに変換
4. 完成したPPTXファイルのパス（`/home/chiba2024/claude-code-lab/my-marketplace/plugins/presentation/output.pptx`）を表示

## HTML生成ルール
- 完全な `<!DOCTYPE html>` から始まるHTMLを生成すること
- 必要なCSS（スタイル）を `<style>` タグ内に全て含めること

## HTML構造の制約（html_to_pptx.py で処理するため厳守すること）

各スライドは必ず以下の構造で出力すること：
```
<div class="slide-wrapper">
  <div class="slide-container [タイプクラス]">
    ...
  </div>
</div>
```

### スライドタイプごとのクラス名と内部構造

#### ① タイトルスライド
`class="slide-container title-slide"`
```html
<h1>タイトルテキスト</h1>
```

#### ② 引用スライド
`class="slide-container"`
```html
<div class="quote-slide">
  <div class="quote-text">引用テキスト（1〜2文）</div>
</div>
```

#### ③ タイルスライド
`class="slide-container content-slide"`
```html
<div class="slide-title">スライドタイトル</div>
<div class="tiled-layout">
  <div class="tile"><div class="tile-text">項目テキスト</div></div>
</div>
```

#### ④ 2カラム（コード＋テキスト）
`class="slide-container content-slide"`
```html
<div class="slide-title">スライドタイトル</div>
<div class="two-column">
  <div class="column">
    <div class="code-container">
      <div class="code-title-bar">ファイル名</div>
      <pre><code>コード本文（spanでハイライト付き）</code></pre>
    </div>
  </div>
  <div class="column">
    <div class="text-column">
      <h3>見出し</h3>
      <p>説明文</p>
    </div>
  </div>
</div>
```

#### ⑤ 2カラム（コード＋問題点）
`class="slide-container content-slide"`
```html
<div class="slide-title">スライドタイトル</div>
<div class="two-column">
  <div class="column">
    <div class="code-container">
      <div class="code-title-bar">ファイル名</div>
      <pre><code>コード本文（spanでハイライト付き）</code></pre>
    </div>
  </div>
  <div class="column">
    <div class="problem-box">
      <h3>問題点タイトル</h3>
      <p>説明</p>
    </div>
  </div>
</div>
```

#### ⑥ SVG/アーキテクチャ図
`class="slide-container content-slide"`
```html
<div class="slide-title">スライドタイトル</div>
<div class="svg-container">
  <svg><!-- SVGで図を自作 --></svg>
</div>
```

#### ⑦ 箇条書き
`class="slide-container content-slide"`
```html
<div class="slide-title">スライドタイトル</div>
<div class="list-container">
  <ul class="bullet-list">
    <li>項目テキスト</li>
  </ul>
</div>
```

## コンテンツ構成の指針
- 要約を避ける。テキストの「構造」「思考モデル」「対比」を視覚的に抽出すること
- 重要な数値・キーワード・鋭い一言を大きく強調すること
- 各スライドは height: 720px に収まるようレイアウトすること
- コードは改変せず記述すること
- SVG図のノード枠線色は #38bff8 で統一すること
- 外部画像URLは使わず、SVGで自作すること
- アーキテクチャ図は Client → API → DB/Storage の流れを明確に図示すること

## シンタックスハイライト
コードブロックには必ずシンタックスハイライトを付けること。`<span class="kw">` 等のクラスをコード内のトークンに手動で付与すること。

### クラスと対応色
- `kw`（キーワード: if, func, return, package等）→ #ff79c6
- `fn`（関数名）→ #50fa7b
- `ty`（型名）→ #8be9fd
- `st`（文字列リテラル）→ #f1fa8c
- `cm`（コメント）→ #6272a4
- `nm`（数値）→ #bd93f9
- `an`（アノテーション・タグ・キー名）→ #ffb86c

---

記事の内容を以下に貼り付けてください：
