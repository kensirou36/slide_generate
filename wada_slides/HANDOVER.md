# 引き継ぎドキュメント — スライド自動生成ツール

このファイルを読めば、**ゼロの状態から続きの開発ができる**ようになっています。
中学2年生でも分かるように、できるだけやさしく書きました。

---

## このプロジェクトは何か？

一言でいうと：
> **Claude Code（AIアシスタント）に「スライド作って」と打つだけで、PowerPointファイルが自動で完成するシステム**

たとえばこう打つだけで：

```
/create-slides "歯科衛生士向けAI基礎" 15 30分
```

デスクトップに `歯科衛生士向けAI基礎_20260507.pptx` が自動で完成します。

デザインは「紺色＋ゴールド」の統一スタイルで、AIが構成・文章・レイアウトを全部考えてくれます。

---

## 全体の仕組み（どんな魔法が起きているか）

コマンドを打つと、Claude Code が裏で4つの「専門家AI（エージェント）」を順番に呼び出します。

```
あなたがコマンドを打つ
        ↓
[1] slide-architect（設計士AI）
    → スライドの構成を考えてJSONというデータを作る

        ↓
[2] slide-writer（コーダーAI）
    → そのデータをもとに「build.js」というプログラムを書く

        ↓
[3] slide-image-gen（画像AI）※画像が必要な場合のみ
    → Googleの画像生成AI（Gemini）で挿絵を作る

        ↓
node build.js を実行（Claude Codeが自動でターミナルで実行）
    → build.js が PowerPoint ファイルを生成する

        ↓
[4] slide-reviewer（レビューAI）
    → build.js のコードをチェックして問題があれば直す

        ↓
デスクトップに .pptx ファイルが完成！
```

---

## ファイル構成（どのファイルが何をするか）

```
V2S/（このプロジェクトフォルダ）
│
├── HANDOVER.md          ← このファイル（引き継ぎ書）
├── README.md            ← 概要説明
├── SPEC.md              ← 開発仕様書（Codexへの依頼書）
├── CLAUDE_slides.md     ← スタイルガイド（Claude.mdにコピーして使う）
├── generate_images.py   ← Gemini APIで画像を生成するPythonスクリプト
│
└── .claude/             ← Claude Code の設定フォルダ
    ├── commands/
    │   └── create-slides.md    ← /create-slides コマンドの本体
    └── agents/
        ├── slide-architect.md  ← 設計士AIの指示書
        ├── slide-writer.md     ← コーダーAIの指示書
        ├── slide-image-gen.md  ← 画像生成AIの指示書
        └── slide-reviewer.md  ← レビューAIの指示書
```

---

## セットアップ手順（Windows 11 の場合）

### 前提：必要なソフト一覧

| ソフト | 何のため | 確認コマンド |
|--------|----------|-------------|
| Node.js | build.js を実行するため | `node --version` |
| npm | パッケージ管理ツール（Node.jsに付属） | `npm --version` |
| pptxgenjs | PowerPointファイルを作るライブラリ | `npm list -g pptxgenjs` |
| Python 3 | 画像生成スクリプトを動かすため | `python --version` |
| Claude Code | AIアシスタントCLIツール | `claude --version` |
| Gemini APIキー | 画像生成のため（なくてもOK） | `echo %GEMINI_API_KEY%` |

---

### ステップ1：Node.js をインストールする

Node.js は「JavaScriptをパソコンで動かすための仕組み」です。
ブラウザの外でJavaScriptを実行できるようになります。

1. https://nodejs.org/ を開く
2. 「LTS」と書かれた緑のボタンをクリックしてダウンロード
3. ダウンロードされた `.msi` ファイルをダブルクリックしてインストール
4. インストール後、**PowerShellかコマンドプロンプトを開き直して**確認：

```powershell
node --version
# v20.x.x などが出ればOK

npm --version
# 10.x.x などが出ればOK
```

---

### ステップ2：pptxgenjs をインストールする

pptxgenjs は「JavaScriptでPowerPointファイルを作れるライブラリ」です。

```powershell
npm install -g pptxgenjs
```

`-g` は「グローバル（どこからでも使える）」という意味です。

確認：
```powershell
npm list -g pptxgenjs
# pptxgenjs@x.x.x が表示されればOK
```

---

### ステップ3：Python 3 をインストールする

Python は「画像生成スクリプト（generate_images.py）を動かすプログラミング言語」です。

1. https://www.python.org/downloads/ を開く
2. 「Download Python 3.x.x」をクリック
3. インストーラーを起動したら、**必ず「Add Python to PATH」にチェックを入れる**
4. 「Install Now」をクリック
5. 確認：

```powershell
python --version
# Python 3.x.x が出ればOK
```

次に、Gemini SDK（Google AIのライブラリ）をインストール：

```powershell
pip install google-genai
```

---

### ステップ4：Claude Code をインストールする

Claude Code は「ターミナル（黒い画面）でClaudeと話せるAIアシスタント」です。
VS Code の拡張機能としても動きます。

#### インストール方法

```powershell
npm install -g @anthropic-ai/claude-code
```

確認：
```powershell
claude --version
```

#### Claude Code の起動方法

プロジェクトフォルダで：
```powershell
cd C:\Users\tomor\Projects\和田歯科様\V2S
claude
```

---

### ステップ5：Gemini APIキーを取得・設定する（画像生成したい場合）

Gemini APIキーは「GoogleのAIに画像を作ってもらうための合言葉（パスワードみたいなもの）」です。

#### 取得方法

1. https://aistudio.google.com を開く
2. Googleアカウントでログイン
3. 左メニューの「Get API Key」をクリック
4. 「Create API key」をクリック
5. 表示されたキー（`AIzaSy...` で始まる文字列）をコピー

#### Windows での設定方法

**方法A：永続的に設定する（推奨）**

1. スタートメニューで「環境変数」と検索
2. 「システム環境変数の編集」を開く
3. 「環境変数」ボタンをクリック
4. ユーザー環境変数の「新規」をクリック
5. 変数名：`GEMINI_API_KEY`、値：コピーしたキーを貼り付け
6. OK → OK で保存
7. PowerShell を開き直して確認：

```powershell
echo $env:GEMINI_API_KEY
# AIzaSy... が表示されればOK
```

**方法B：その場だけ設定する（試したいとき）**

```powershell
$env:GEMINI_API_KEY = "ここにキーを貼り付け"
```

---

### ステップ6：このプロジェクトのファイルを Claude Code の所定の場所にコピーする

Claude Code は `~/.claude/` フォルダ（Windowsでは `C:\Users\ユーザー名\.claude\`）にある
ファイルを読んで動きます。以下のコマンドでコピーします。

PowerShell で実行：

```powershell
# フォルダを作成（すでにあっても問題なし）
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\.claude\commands"
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\.claude\agents"

# コマンドファイルをコピー
Copy-Item -Path "C:\Users\tomor\Projects\和田歯科様\V2S\.claude\commands\create-slides.md" `
          -Destination "$env:USERPROFILE\.claude\commands\create-slides.md" -Force

# エージェントファイルをコピー
Copy-Item -Path "C:\Users\tomor\Projects\和田歯科様\V2S\.claude\agents\slide-architect.md" `
          -Destination "$env:USERPROFILE\.claude\agents\slide-architect.md" -Force
Copy-Item -Path "C:\Users\tomor\Projects\和田歯科様\V2S\.claude\agents\slide-writer.md" `
          -Destination "$env:USERPROFILE\.claude\agents\slide-writer.md" -Force
Copy-Item -Path "C:\Users\tomor\Projects\和田歯科様\V2S\.claude\agents\slide-image-gen.md" `
          -Destination "$env:USERPROFILE\.claude\agents\slide-image-gen.md" -Force
Copy-Item -Path "C:\Users\tomor\Projects\和田歯科様\V2S\.claude\agents\slide-reviewer.md" `
          -Destination "$env:USERPROFILE\.claude\agents\slide-reviewer.md" -Force

# 画像生成スクリプトをコピー
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\Desktop\AI_Slides"
Copy-Item -Path "C:\Users\tomor\Projects\和田歯科様\V2S\generate_images.py" `
          -Destination "$env:USERPROFILE\Desktop\AI_Slides\generate_images.py" -Force
```

コピー先の構造（完成形）：
```
C:\Users\ユーザー名\
└── .claude\
    ├── CLAUDE.md          ← ここにスタイルガイドを追記する（次のステップ）
    ├── commands\
    │   └── create-slides.md   ← /create-slides コマンドの本体
    └── agents\
        ├── slide-architect.md
        ├── slide-writer.md
        ├── slide-image-gen.md
        └── slide-reviewer.md
```

---

### ステップ7：スタイルガイドを CLAUDE.md に追記する

`CLAUDE_slides.md` の内容を、Claude Code のメモリ（CLAUDE.md）に追加します。
これをしないと、スライドのデザイン設定（色・フォントなど）が Claude に伝わりません。

#### どこに追記するか

- **全プロジェクトで使いたい場合**：`C:\Users\ユーザー名\.claude\CLAUDE.md` に追記
- **このプロジェクトだけで使いたい場合**：`C:\Users\tomor\Projects\和田歯科様\V2S\CLAUDE.md` に追記

PowerShell で追記：

```powershell
Get-Content "C:\Users\tomor\Projects\和田歯科様\V2S\CLAUDE_slides.md" | `
  Add-Content "$env:USERPROFILE\.claude\CLAUDE.md"
```

#### ブランド設定を書き換える（任意）

追記した `CLAUDE.md` を開いて、以下の部分を自分のクリニック情報に書き換えます：

```
クリニック名: {{CLINIC_NAME}}    ← 例: 和田歯科クリニック
講師名:       {{INSTRUCTOR}}     ← 例: 和田 先生
ブランド名:   {{BRAND}}          ← 例: 和田 AI Academy
```

書き換えなくてもデフォルト値で動きます。

---

## /create-slides コマンドの詳細説明

### コマンドの書き方

```
/create-slides "テーマ" 枚数 時間
```

### 各引数（入力項目）の意味

#### 引数1：テーマ（必須）

```
"歯科衛生士向けAI基礎"
```

- スライドの**タイトル・テーマ**です
- ファイル名にもなります（`歯科衛生士向けAI基礎_20260507.pptx`）
- 日本語OK。スペースを含む場合は `"` で囲みます

例：
```
"院内感染対策セミナー"
"新人スタッフ研修"
"患者向け口腔ケア講座"
```

#### 引数2：枚数（省略可、デフォルト15）

```
15
```

- 作成するスライドの**枚数**です
- 枚数によってClaudeの動き方が変わります：

| 枚数 | モード | 説明 |
|------|--------|------|
| 1〜15枚 | シングルモード | エージェントを1つずつ順番に実行 |
| 16〜50枚 | ライトTeamsモード | slide-writer を分割して並列実行 |
| 51枚以上 | フルTeamsモード | 全エージェントを並列実行（速い） |

#### 引数3：時間（省略可、デフォルト30分）

```
30分
```

- **発表時間**です
- Claude がこの時間に合わせて情報量・密度を調整します
- 30分なら軽め、1時間なら詳しめのスライドになります

例：`30分` `45分` `1時間` `2時間`

---

### コマンド例

```
/create-slides "歯科衛生士向けAI基礎" 15 30分
/create-slides "院内感染対策セミナー" 30 1時間
/create-slides "新人スタッフ研修" 50 2時間
```

引数を省略すると、Claude が対話形式で聞いてきます：
```
/create-slides
```

---

## Claude Code が自動で実行すること

コマンドを打った後、Claude Code は以下を**自動で**やります。
人間がやることはありません。

### Claude Code が実行する主なコマンド

#### 出力フォルダの作成

```powershell
New-Item -ItemType Directory -Force -Path "$env:USERPROFILE\Desktop\AI_Slides"
```

#### build.js の構文チェック

```powershell
node --check "C:\Users\tomor\Desktop\AI_Slides\build.js"
```

build.js を実行する前に、文法エラーがないか確認します。

#### build.js の実行（PowerPointファイルの生成）

```powershell
node "C:\Users\tomor\Desktop\AI_Slides\build.js"
```

これにより `.pptx` ファイルが生成されます。

#### 画像生成（Gemini APIキーがある場合）

```powershell
echo '[{"prompt":"...","filename":"..."}]' | python "$env:USERPROFILE\Desktop\AI_Slides\generate_images.py"
```

#### 完成ファイルを開く（任意）

```powershell
Start-Process "$env:USERPROFILE\Desktop\AI_Slides\歯科衛生士向けAI基礎_20260507.pptx"
```

---

## 出力ファイルの場所

```
C:\Users\ユーザー名\Desktop\AI_Slides\
├── 歯科衛生士向けAI基礎_20260507.pptx   ← 完成したPowerPoint
├── build.js                              ← Claude が書いたプログラム（毎回上書き）
└── images\                               ← 画像生成した場合
    ├── slide_03.png
    └── slide_07.png
```

---

## トラブルシュート

### Q. `/create-slides` と打ってもコマンドが認識されない

```
→ ~/.claude/commands/create-slides.md が存在するか確認
→ Claude Code を一度終了して再起動する
```

確認コマンド：
```powershell
Test-Path "$env:USERPROFILE\.claude\commands\create-slides.md"
# True が出ればOK
```

---

### Q. `node: command not found` と出る

```
→ Node.js がインストールされていない
→ https://nodejs.org/ からインストールして、PowerShell を開き直す
```

---

### Q. `pptxgenjs が見つからない` というエラーが出る

```
→ npm install -g pptxgenjs を再実行
```

確認：
```powershell
npm list -g pptxgenjs
npm root -g   # グローバルのインストール先を確認
```

---

### Q. 画像生成でエラーが出る

```
→ GEMINI_API_KEY が設定されているか確認
→ pip install google-genai が完了しているか確認
→ APIキーが正しいか aistudio.google.com で確認
```

確認：
```powershell
echo $env:GEMINI_API_KEY   # キーが表示されればOK
python -c "import google.genai; print('OK')"   # OKが出ればOK
```

画像生成エラーが出ても、スライド自体は画像なしで生成されます。

---

### Q. フォントが崩れて見える

```
→ このプロジェクトはWindows（游ゴシック）とmacOS（ヒラギノ）の両方に対応しています
→ build.js の中でOSを自動判定してフォントを切り替えています
→ Windows のみで動かす場合は特に設定不要
```

---

### Q. pptx ファイルが生成されるが中身が空・崩れている

```
→ build.js の中身を Claude Code で確認してもらう
→ 「build.jsを確認してエラーを直して」と Claude Code に伝える
```

---

## デザインをカスタマイズしたいとき

### 色を変えたい

`CLAUDE_slides.md`（または追記した `CLAUDE.md`）の「カラーパレット」を編集します：

```javascript
// 現在のデフォルト（紺×ゴールド）
const NAVY  = "0B1F3A";   // 濃紺
const GOLD  = "C8A96A";   // ゴールド

// 例：深緑×ベージュに変えたい場合
const NAVY  = "1A3D2E";   // 深緑
const GOLD  = "D4C5A0";   // ベージュ
```

色の16進数コードは https://color-hex.com などで調べられます。

### クリニック名・講師名を変えたい

`CLAUDE.md` の以下の部分を書き換えます：

```
クリニック名: 和田歯科クリニック
講師名:       和田 先生
ブランド名:   和田 Dental AI Academy
```

---

## 現在の開発状況

### 完成しているもの

- `/create-slides` コマンド本体
- 4つのエージェント（設計・執筆・画像・レビュー）
- デザインシステム（紺×ゴールド、6種のスライドレイアウト）
- Windows / macOS 両対応

### 今後の課題・やること

- `SPEC.md` を参照（Codexへの依頼仕様書として作成済み）
- 実際のスライド生成テストと品質確認
- 和田歯科クリニック向けのブランド設定（クリニック名・講師名の記入）

---

## GitHub リポジトリ

https://github.com/tomorou1012/wada_slides

このリポジトリをクローンすれば開発を再開できます：

```powershell
git clone https://github.com/tomorou1012/wada_slides.git
cd wada_slides
```

---

## 連絡先・制作

Dental AI Academy / 白崎 俊
