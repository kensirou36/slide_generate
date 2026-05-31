# Keynote スライド作成ガイド（紺×ゴールド スタイル）

このファイルは `~/.claude/CLAUDE.md` または プロジェクト直下 `CLAUDE.md` に追記して使う。
スキル `/create-slides` の参照スタイルガイド。

---

## ブランド設定（ここだけ自分用に書き換える）

```
クリニック名: {{CLINIC_NAME}}    ← 例: 〇〇歯科クリニック
講師名:       {{INSTRUCTOR}}     ← 例: 山田 太郎
ブランド名:   {{BRAND}}          ← 例: 〇〇 AI Academy
```

スライド内のフッター・講師紹介・タイトルなどに使われる。
最初は何も書き換えずに使ってもOK（デフォルト値で生成される）。
配色を変えたくなったら下の「カラーパレット」を書き換える。

---

## 実行環境

```bash
npm list -g pptxgenjs || npm install -g pptxgenjs
echo $GEMINI_API_KEY  # 画像生成に使う。aistudio.google.com で取得
```

### 実行フロー

```bash
cd ~/Desktop/AI_Slides
# Claude Code で /create-slides "テーマ名" 枚数 時間 を実行
open *.pptx                            # Keynoteで開く
```

---

## デザインシステム（紺×ゴールド）

### カラーパレット

```javascript
const NAVY       = "0B1F3A";   // プライマリ背景・ヘッダー
const NAVY_MID   = "1A3358";   // セクション扉・カード背景（暗）
const NAVY_LIGHT = "2A4F7C";   // サブ背景
const GOLD       = "C8A96A";   // アクセント・ライン・番号
const WHITE      = "FFFFFF";
const LIGHT_BG   = "EEF0F4";   // カード背景（明）
const DARK_TEXT  = "1E1E1E";
const GRAY       = "888888";   // フッター・サブテキスト
const GREEN      = "27AE60";   // ポジティブ（After側）
const ORANGE     = "E67E22";   // ネガティブ（Before側）
```

配色を変えたい場合はこの定数を書き換えるだけでOK。
（例: 紺→深緑にしたいなら NAVY 系を緑系に置換）

### フォント・サイズ

```javascript
// メインタイトル
fontSize: 40-44, bold: true, fontFace: "Arial Black"
// 日本語太字
fontFace: "Hiragino Sans W6"
// 日本語通常
fontFace: "Hiragino Sans W3", fontSize: 16-18
// セクションラベル（小文字赤→GOLD）
fontSize: 12, bold: true, color: GOLD, fontFace: "Arial"
// カード番号
fontSize: 52, bold: true, color: GOLD, fontFace: "Arial Black"
// コード・コマンド
fontSize: 13, fontFace: "Courier New"
// フッター
fontSize: 11, color: GRAY
```

### スライドサイズ

```javascript
pres.layout = 'LAYOUT_WIDE';  // 13.3" × 7.5" (16:9)
```

### ブランドフッター

```javascript
function addFooter(slide) {
  slide.addText("{{CLINIC_NAME}}", {
    x: 0.5, y: 6.9, w: 6, h: 0.4,
    fontSize: 11, color: GRAY, fontFace: "Hiragino Sans W3",
  });
}
```

---

## スライドタイプ

### Type A: セクション扉（紺背景）
- 背景: NAVY
- 左: 大きな番号（暗いグレー・160-180pt）
- 右: SECTIONラベル（GOLD 14pt）＋タイトル（白52pt）＋GOLDライン＋GOLDサブタイトル
- 用途: タイトル、セクション区切り

### Type B: 概要カード（3〜4カラム）
- 白背景、GOLDトップライン
- カード: 番号（GOLD 48pt）→ 絵文字 → タイトル → 説明
- shadow付き白矩形

### Type C: デモスライド（左テキスト＋右パネル）
- 白背景
- 左1/3: ラベル（GOLD 12pt）＋タイトル（NAVY 36pt）＋GOLDライン＋本文
- 右2/3: 画像 or NAVYパネル＋白テキスト

### Type D: ステップ解説
- 白背景＋NAVYヘッダー帯（1.3"）＋GOLDライン
- 3カラムカード（STEP番号GOLD → タイトル → GOLD線 → 説明）

### Type E: Before/After
- 左: LIGHT_BG矩形＋ORANGE見出し
- 右: NAVY矩形＋GREEN見出し
- 中央: GOLD→矢印
- 下部: NAVY帯＋メッセージ

### Type F: 2カラム比較
- 左: LIGHT_BG（❌ ORANGE見出し）
- 右: NAVY（✅ GREEN見出し）

---

## コンテンツルール

### AI感を排除する絶対ルール
- 禁止語: 「革命」「変革」「パラダイムシフト」「最適化」「シナジー」「イノベーション」「ソリューション」
- 「〜を実現」「〜の未来」「〜の可能性」のような曖昧表現を避ける
- 体言止めか「だ・である」調
- 具体例・数字・現場感のある表現

---

## 注意事項

- 色指定は `#` なし（pptxgenjs仕様）: `"0B1F3A"` ○ / `"#0B1F3A"` ×
- shadowオブジェクトは使い回し禁止（毎回新規生成）
- 出力先: `~/Desktop/AI_Slides/`
- 出力後 `open *.pptx` でKeynoteが開く
