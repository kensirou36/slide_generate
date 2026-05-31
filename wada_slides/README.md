# /create-slides スキル — セミナースライド自動生成

PptxGenJS + Claude Code でセミナースライド（pptx）を自動生成するスキル一式。
Claude Code に `/create-slides "テーマ" 枚数 時間` と打つだけで、紺×ゴールド配色のKeynote用スライドを作る。

## できること

- 構成設計 → コード執筆 → 画像生成（Gemini）→ ビルド を自動で進める
- 15枚以下: シングルモード、16〜50枚: ライトTeams、50枚超: フルTeams（並列実行）
- 11種のレイアウト（セクション扉 / カード / Before-After / ステップ解説 など）
- AI臭い言葉は自動排除

## 前提

- macOS（Keynote / Hiragino フォント想定）
- Node.js（`npm`が使える）
- Python 3
- Claude Code（CLI）インストール済み — https://claude.com/claude-code
- Gemini APIキー — https://aistudio.google.com で無料取得

## インストール手順

### 1. ファイルを所定の場所に配置

```bash
# Claude Code のスキル定義（スラッシュコマンドとエージェント）
mkdir -p ~/.claude/commands ~/.claude/agents
cp .claude/commands/create-slides.md ~/.claude/commands/
cp .claude/agents/slide-*.md ~/.claude/agents/

# 画像生成スクリプト（Geminiでイラスト生成）
mkdir -p ~/Desktop/AI_Slides
cp AI_Slides/generate_images.py ~/Desktop/AI_Slides/
```

### 2. スタイルガイドを Claude Code に読ませる

`CLAUDE_slides.md` の中身を、以下のどちらかにコピペする:

- **A) 全プロジェクトで使う場合**: `~/.claude/CLAUDE.md` に追記
- **B) 特定プロジェクトのみ**: そのフォルダの `CLAUDE.md` に追記

ファイル冒頭の「ブランド設定」だけ自分用に書き換える（クリニック名・講師名）。
最初は書き換えなくてもデフォルト値で動く。

### 3. 必要なツールをインストール

```bash
# pptxgenjs（PPTX生成）
npm install -g pptxgenjs

# Gemini SDK（画像生成）
pip3 install google-genai
```

### 4. APIキーを設定

`~/.zshrc` か `~/.bash_profile` に追記:

```bash
export GEMINI_API_KEY="ここにaistudio.google.comで取得したキー"
```

設定後、ターミナルを開き直すか `source ~/.zshrc`。

## 使い方

Claude Code を起動して、スラッシュコマンドを叩く:

```
/create-slides "歯科衛生士向けAI基礎" 15 30分
/create-slides "院内感染対策セミナー" 30 1時間
/create-slides "新人スタッフ研修" 50 2時間
```

引数なしでも動く（テーマ・枚数・時間を対話で聞いてくる）:

```
/create-slides
```

完成すると `~/Desktop/AI_Slides/` に `.pptx` が出力され、Keynoteが自動で開く。

## テイストを変えたいとき

最初はデフォルトの紺×ゴールドのまま使うのがおすすめ（迷わなくて済む）。
慣れてきたら `CLAUDE_slides.md`（または追記先の CLAUDE.md）の「カラーパレット」セクションを書き換えれば、配色がまるっと変わる。

```javascript
// 例: 紺×ゴールド → 深緑×ベージュ
const NAVY       = "0B1F3A";   →  "1A3D2E";
const GOLD       = "C8A96A";   →  "D4C5A0";
```

## ファイル構成

```
create-slides-skill/
├── README.md                          ← この説明書
├── CLAUDE_slides.md                   ← スタイルガイド（CLAUDE.mdに追記する）
├── .claude/
│   ├── commands/
│   │   └── create-slides.md           ← スラッシュコマンド本体
│   └── agents/
│       ├── slide-architect.md         ← 構成設計エージェント
│       ├── slide-writer.md            ← コード執筆エージェント
│       ├── slide-image-gen.md         ← 画像生成エージェント
│       └── slide-reviewer.md          ← レビューエージェント
└── AI_Slides/
    └── generate_images.py             ← Python画像生成スクリプト
```

## トラブルシュート

**Q. `/create-slides` がコマンド一覧に出ない**
→ `~/.claude/commands/create-slides.md` が存在するか確認。Claude Code を再起動。

**Q. 画像生成でエラーが出る**
→ `echo $GEMINI_API_KEY` でキーが設定されてるか確認。
→ `pip3 install google-genai` で SDK が入っているか確認。

**Q. pptxgenjs が見つからない**
→ `npm install -g pptxgenjs` を再実行。`npm root -g` で global パスを確認。

**Q. フォントが汚い**
→ macOSのHiraginoフォント前提。Windowsの場合はフォント名を Meiryo などに置換。

## 制作

Dental AI Academy / 白崎 俊
