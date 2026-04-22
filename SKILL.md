---
name: translate-pptx
description: "PowerPointファイル(.pptx)を別の言語に翻訳するスキル。既存のPPTXを入力として受け取り、テキストを翻訳した上でフォントサイズを自動調整し、元のレイアウトを保持した翻訳済みPPTXを出力する。ユーザーが「PPTXを翻訳して」「スライドを日本語に」「PowerPointを英語に変換」などと言ったときに使用する。"
---

# PPTX 翻訳スキル

既存のPPTXファイルのテキストを別言語へ翻訳し、翻訳後テキストが元のテキストボックスに収まるようフォントサイズを自動調整する。

## 前提スキル

このスキルは **pptx スキル** の上位ワークフローとして機能する。pptxスキルのスクリプト（unpack.py, clean.py, pack.py）を活用する。

---

## ワークフロー概要

```
1. 準備・確認
2. PPTXを解析（テキスト抽出）
3. 翻訳（3ラウンドのレビュー・修正）
4. フォントサイズ調整（テキストボックス内）
5. 翻訳テキストをXMLに反映
5b. オーバーラップ修正（テキストと画像の重なり防止）
6. QA・検証
```

---

## Step 1: 準備・確認

ユーザーに以下を確認する（明確でない場合）：

- **入力ファイル**: 翻訳対象のPPTXファイルパス
- **翻訳先言語**: デフォルトは日本語
- **翻訳元言語**: 明示されていない場合はファイルを確認して判断
- **出力ファイル名**: デフォルトは `<元ファイル名>_ja.pptx`（日本語の場合）
- **専門用語の指示**: 固有名詞や技術用語で翻訳しないものがあれば確認

---

## Step 2: PPTXの解析

### 2-1. テキスト内容を把握する

```bash
python -m markitdown input.pptx
```

スライドの内容、構造、言語を確認する。

### 2-2. PPTXを解凍する

```bash
python <pptx_skill_scripts_dir>/office/unpack.py input.pptx unpacked/
```

`<pptx_skill_scripts_dir>` は pptxスキルのscripts/officeディレクトリへのパス。通常:
`~/.claude/plugins/local/pptx/skills/pptx/scripts/office/`

### 2-3. テキストフレーム情報を抽出する

```bash
python <this_skill_dir>/scripts/adjust_fontsize.py extract-all unpacked/ > /tmp/texts_for_translation.json
```

`<this_skill_dir>` は このスキルのディレクトリ:
`~/.claude/skills/translate-pptx/`

出力されたJSONを確認し、翻訳が必要なテキストを把握する。

### 2-4. スライド構造を確認する（任意）

```bash
python <pptx_skill_scripts_dir>/../thumbnail.py input.pptx
```

サムネイルで視覚的なレイアウトを確認する。

---

## Step 3: 翻訳（3ラウンドレビュー）

**重要**: 翻訳は3ラウンドで行う。単純な直訳で終わらせず、自然な表現になるまで繰り返し改善する。

### 翻訳対象テキストの整理

`/tmp/texts_for_translation.json` を読み込み、翻訳が必要なテキストをリストアップする。

翻訳不要なもの（スキップ）：
- 固有名詞・製品名（ユーザーが指示した場合を除く）
- URLやコード
- 数字・記号のみのテキスト

### ラウンド1: 初回翻訳（正確性重視）

各テキストを翻訳する。この段階では正確な意味の伝達を優先する。

翻訳時の注意点（日本語の場合）：
- 敬体（です・ます調）で統一する
- 技術用語は一般的な日本語訳を使用する
- 文脈を考慮して適切な訳語を選ぶ

### ラウンド2: 自然さのレビュー

ラウンド1の翻訳を見直し、以下をチェックする：

- [ ] 日本語として自然な語順か
- [ ] 直訳っぽい不自然な表現がないか（"〜を行う" など多用していないか）
- [ ] 文体（です/ます vs だ/である）が一貫しているか
- [ ] スライドの文脈・トーンに合っているか
- [ ] 箇条書きなら簡潔で並列性があるか
- [ ] 専門用語の訳語が一貫しているか

問題があれば修正する。

### ラウンド3: 最終磨き上げ

ラウンド2の結果を再度確認：

- [ ] 全スライドを通して用語が統一されているか
- [ ] タイトルと本文の関係性が保たれているか
- [ ] 余分な助詞・助動詞がないか（簡潔さの確認）
- [ ] 元のスライドのニュアンス・トーンが保たれているか

特にプレゼンテーション特有の表現（体言止め、短い箇条書きなど）を適切に使えているか確認する。

### 翻訳結果をJSONに保存

`/tmp/texts_for_translation.json` の各エントリの値を翻訳済みテキストで更新し、`/tmp/translations.json` として保存する。

```json
{
  "_instructions": "...",
  "translations": {
    "slide1.xml::2|0": "翻訳済みテキスト",
    "slide1.xml::3|0": "別の翻訳",
    ...
  }
}
```

---

## Step 4: フォントサイズ調整

翻訳後テキストが元のテキストボックスに収まるか確認・調整する。

```bash
python <this_skill_dir>/scripts/adjust_fontsize.py adjust-all unpacked/ /tmp/translations.json
```

スクリプトは以下を行う：
1. 各テキストフレームのサイズと現在のフォントサイズを読み取る
2. 翻訳後テキストの視覚的な幅・高さを推定
3. はみ出す場合はフォントサイズを縮小（最小65%まで）
4. `spAutoFit`（ボックス自動拡張）に設定されたフレームはスキップ

**手動調整が必要なケース**：
- スクリプトの推定が不正確な場合（特に複雑なレイアウト）
- 65%以下に縮小が必要な場合（内容を要約する方が好ましい）

---

## Step 5: 翻訳テキストをXMLに反映

スライドXMLを直接編集し、翻訳済みテキストを書き込む。

### 編集方針

1. 各スライドXML（`unpacked/ppt/slides/slide*.xml`）を読み込む
2. `<a:t>` タグ内のテキストを翻訳済みテキストに置き換える
3. **Editツールを使用**（sedやスクリプトでなく）
4. フォントサイズ（`sz`属性）はStep 4で調整済みのため、基本的に変更不要

### 言語属性の更新

`<a:rPr>` の `lang` 属性を翻訳先言語のコードに更新する：

| 言語 | langコード |
|------|-----------|
| 日本語 | `ja-JP` |
| 英語（米国） | `en-US` |
| 英語（英国） | `en-GB` |
| 中国語（簡体字） | `zh-CN` |
| 韓国語 | `ko-KR` |
| ドイツ語 | `de-DE` |
| フランス語 | `fr-FR` |

例：
```xml
<!-- 変更前 -->
<a:rPr lang="en-US" sz="2400" b="1">
<!-- 変更後（日本語訳時） -->
<a:rPr lang="ja-JP" sz="2400" b="1">
```

### 長いテキストの処理

翻訳後に明らかにテキストが長すぎる場合（フォントを65%以下にする必要がある）：

1. 内容を要約・簡略化する
2. 箇条書きに分割する
3. ユーザーに確認して対応方針を決める

---

## Step 5b: オーバーラップ修正

翻訳後テキストと画像が空間的に重なる問題を自動検出・修正する。

**adjust_fontsize.py との違い**：
- `adjust_fontsize.py` はテキストボックス自身の寸法だけを見て縮小する
- `fix_overlap.py` はスライド上の**画像の位置**を考慮し、テキストが画像エリアに食い込む場合に縮小する

### 実行

```bash
python <this_skill_dir>/scripts/fix_overlap.py fix unpacked/
```

検出のみ（XML変更なし）でレポートを確認したい場合:

```bash
python <this_skill_dir>/scripts/fix_overlap.py check unpacked/
```

### 検出するオーバーラップの種類

| 種別 | 説明 | 例 |
|------|------|----|
| **縦方向** | テキスト行が下の画像の上端より下まで伸びる | body テキストが棒グラフや写真に重なる |
| **横方向** | テキストボックスの幅が右隣の画像に食い込む | 本文が右側の資料画像に重なる |

### 修正ロジック

1. スライドの画像（`<p:pic>`）の bounding box を取得
2. 各テキスト形状について、隣接画像により制約される **有効幅** と **利用可能高さ** を計算:
   - `effective_width = min(画像左端) - テキスト左端 - lIns - rIns`（右側に画像がある場合）
   - `available_height = min(画像上端) - テキスト上端`（下に画像がある場合）
3. 現フォントサイズでのテキスト推定高さ > 利用可能高さ なら縮小率を計算:
   ```
   scale = available_height / required_height
   new_sz = snap_to_whole_pt(max(old_sz × scale, old_sz × 0.65))
   ```
4. `spAutoFit`（自動拡張ボックス）はスキップ

テキスト形状に明示的な位置情報がない場合（レイアウト継承）は、スライドレイアウトXMLから自動取得する。

### クリーンアップと再パック

```bash
python <pptx_skill_scripts_dir>/../clean.py unpacked/
python <pptx_skill_scripts_dir>/pack.py unpacked/ output_ja.pptx --original input.pptx
```

---

## Step 6: QA・検証

### コンテンツ確認

```bash
python -m markitdown output_ja.pptx
```

- 全テキストが翻訳されているか確認
- 翻訳漏れや文字化けがないか確認

### 視覚確認（強く推奨）

```bash
python <pptx_skill_scripts_dir>/soffice.py --headless --convert-to pdf output_ja.pptx
pdftoppm -jpeg -r 150 output_ja.pdf slide
```

生成された画像で以下を確認：

- テキストがテキストボックスからはみ出していないか
- フォントサイズが小さすぎて読めなくなっていないか
- レイアウトが崩れていないか
- 翻訳が正しく反映されているか

---

## スクリプトパスの参照

このスキルで使用する主なスクリプトパス：

| スクリプト | 用途 |
|-----------|------|
| `~/.claude/plugins/local/pptx/skills/pptx/scripts/office/unpack.py` | PPTXを解凍 |
| `~/.claude/plugins/local/pptx/skills/pptx/scripts/office/pack.py` | PPTXを再パック |
| `~/.claude/plugins/local/pptx/skills/pptx/scripts/clean.py` | 不要ファイルを削除 |
| `~/.claude/plugins/local/pptx/skills/pptx/scripts/thumbnail.py` | サムネイル生成 |
| `~/.claude/skills/translate-pptx/scripts/adjust_fontsize.py` | テキストボックス内フォントサイズ調整 |
| `~/.claude/skills/translate-pptx/scripts/fix_overlap.py` | テキスト・画像オーバーラップ検出・修正 |

---

## フォントサイズ調整の原理

**視覚的な文字幅の計算**：
- CJK文字（漢字・ひらがな・カタカナ）: フォントサイズの 1.0 倍
- ラテン文字: フォントサイズの 0.55 倍
- スペース: フォントサイズの 0.25 倍

**縮小が必要な条件**：
翻訳後テキストの推定高さ > 元のテキストボックス高さ（または元テキストの推定高さ）

**縮小の計算式**：
```
scale = available_height / translated_height_needed
new_sz = max(original_sz × scale, original_sz × 0.65)
```

最小65%の制限を設けているため、それ以下の縮小が必要な場合はテキストの要約を検討する。

---

## よくある注意点

### 英語→日本語翻訳の特性

- 日本語の文字はフォントサイズに対して横幅が大きいため、字数が少なくても横幅が必要
- 英語の長い文章は日本語では短くなる傾向がある（文字数で約40-60%）
- ただし1文字の視覚幅が2倍になるため、実際の必要幅はほぼ同等のケースが多い

### テキストボックスの autofit 設定

- `spAutoFit`: ボックスが自動拡張 → フォント調整不要
- `normAutofit`: テキストが自動縮小 → フォント調整は念のため実施
- `noAutofit`: 固定サイズ → 必ずフォント調整が必要

### 分割テキストラン

1つの段落内に複数の `<a:r>` がある場合、それぞれ個別に翻訳文を分割して当てはめるのは困難。
その場合は段落全体を1つの `<a:r>` にまとめ、元の書式（太字・フォントサイズ）を引き継ぐ方針でよい。

---

## 成果物の報告

完了時にユーザーへ報告する内容：
1. 出力ファイルのパス
2. 翻訳したスライド数・テキストブロック数
3. フォントサイズを調整したテキストボックス（あれば）
4. 翻訳で工夫した点や注意した用語
5. ユーザーが確認・修正すべき箇所（あれば）
