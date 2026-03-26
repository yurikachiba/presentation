# Presentation Plugin

記事からプレゼンテーションHTMLを生成し、PowerPointに変換するプラグイン。

## インストール

```bash
/plugin marketplace add https://github.com/dreamcareer/claude-code-lab.git
/plugin install presentation-plugin@my-plugins
```

## 使い方

### 1. HTMLスライドを生成

```bash
/presentation
```

記事の内容を貼り付けると、プレゼンテーション用のHTMLが生成されます。

### 2. HTMLをPowerPointに変換

生成されたHTMLを保存し、変換スクリプトを実行します：

```bash
python html_to_pptx.py input.html output.pptx
```

### 必要なライブラリ

```bash
pip install beautifulsoup4 python-pptx cairosvg
```

## 機能

### スライドタイプ

1. **タイトルスライド** - プレゼンテーションの表紙
2. **引用スライド** - 重要な一言を大きく表示
3. **タイルスライド** - 要点を4分割表示
4. **箇条書きスライド** - リスト形式で情報整理
5. **2カラム（コード＋テキスト）** - コードと説明を並列表示
6. **2カラム（コード＋問題点）** - コードと問題点を対比
7. **SVGアーキテクチャ図** - システム構成を図解

### 特徴

- **構造抽出**: 記事の「構造」「思考モデル」「対比」を視覚化
- **シンタックスハイライト**: コードブロックに自動で色付け
- **SVG図の自動生成**: アーキテクチャ図をSVGで自作
- **レスポンシブ**: 720px高に最適化されたレイアウト

## スライド構造の制約

生成されるHTMLは `html_to_pptx.py` で処理されることを前提としています。

### 基本構造

```html
<div class="slide-wrapper">
  <div class="slide-container [タイプクラス]">
    <!-- スライドの内容 -->
  </div>
</div>
```

### シンタックスハイライトのクラス

| クラス | 用途 | 色 |
|--------|------|-----|
| `kw` | キーワード (if, func, return等) | #ff79c6 |
| `fn` | 関数名 | #50fa7b |
| `ty` | 型名 | #8be9fd |
| `st` | 文字列リテラル | #f1fa8c |
| `cm` | コメント | #6272a4 |
| `nm` | 数値 | #bd93f9 |
| `an` | アノテーション・タグ・キー名 | #ffb86c |

## 例

### 入力（記事）

```
タイトル: PHPからGoへの移行
内容: 6ヶ月かけて、Go + TypeScript + Docker の構成に全面移植しました...
```

### 出力（HTML）

- タイトルスライド: "PHPからGoへの移行"
- 引用スライド: "6ヶ月かけて全面移植"
- タイルスライド: 要件4点（型安全、自動化など）
- コード＋説明: Goのハンドラ構造
- アーキテクチャ図: Client → API → DB の流れ

### 最終成果物

`output.pptx` - PowerPointプレゼンテーション（13.33 x 7.5インチ）

## トラブルシューティング

### SVG変換が失敗する

`cairosvg` のインストールが必要です：

```bash
pip install cairosvg
```

Linux の場合、追加のシステムパッケージが必要な場合があります：

```bash
# Ubuntu/Debian
sudo apt-get install libcairo2-dev

# macOS
brew install cairo
```

### 日本語フォントが表示されない

PowerPoint でフォントが見つからない場合、システムにMeiryoフォントをインストールしてください。

## ライセンス

MIT
