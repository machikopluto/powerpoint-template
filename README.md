# PowerPoint Template Generator

Node.js + [PptxGenJS](https://github.com/gitbrent/PptxGenJS) で、統一デザインの配布用スライド（.pptx）をコードから自動生成するテンプレートです。

背景画像やアイコンを差し替えるだけで、自分だけのオリジナルスライドが作れます。

---

## セットアップ

```bash
# 1. リポジトリをクローン
git clone https://github.com/machikopluto/powerpoint-template.git
cd powerpoint-template

# 2. 依存パッケージをインストール
npm install

# 3. サンプルスライドを生成
node generate_demo.js
node generate_sample_heading_infographic.js
```

ダウンロードしたフォルダの場所をClaudeCodeで指定して、そこで、会話ベースで作りたいスライド資料の内容を伝えてみてください。
例：「画像生成AIのツール一覧が分かる一枚のスライド資料を作成して」
`outputs/` フォルダに `.pptx` ファイルが生成されます。PowerPoint や Google Slides で開いてください。

---

## フォルダ構成

```
powerpoint-template/
├── assets/
│   ├── page-background.png   ← スライド全面の背景画像
│   └── icons/                ← スライド内で使うアイコン（200種類以上）
├── inputs/                   ← 構成案ファイルを置く場所
├── outputs/                  ← 生成された .pptx の出力先
├── generate_demo.js          ← サンプル1: 会社説明資料（5ページ）
├── generate_sample_heading_infographic.js  ← サンプル2: 見出し＆インフォグラフィック（5ページ）
└── package.json
```

---

## カスタマイズ方法

### 背景画像を差し替える

`assets/page-background.png` を好きな画像に置き換えてください。

- **サイズ**: 16:9 比率（推奨 1920×1080px 以上）
- **形式**: PNG または JPG
- **ファイル名**: `page-background.png` のまま上書きすればコードの変更は不要

### アイコンを差し替える・追加する

`assets/icons/` フォルダにアイコン画像を追加・差し替えできます。

- **形式**: PNG（透過背景推奨）
- **スタイル**: モノクロ線画が全体デザインと馴染みます
- コード内で `assets/icons/ファイル名.png` のパスを指定して使用します

### 収録アイコン一覧（抜粋）

| カテゴリ | 例 |
|---------|-----|
| ビジネス | laptop, briefcase, handshake, analytics, presentation |
| 人物 | avatar, user, team, group, leader |
| ドキュメント | document, book, folder, clipboard, file |
| コミュニケーション | chat, envelope, phone call, conversation |
| 設定・ツール | setting, wrench, plug, flask |
| 建物 | office-building, school-building, hospital, store |

全アイコンは `assets/icons/` フォルダで確認できます。

---

## デザインシステム

すべてのスライドは共通のデザインルールに従っています。

### レイアウト

- **16:9 ワイドスクリーン**（13.33 × 7.5 インチ）
- 全面にグラデーション背景画像を配置
- 中央に白い角丸カード（コンテンツエリア）

### カラーパレット

| 用途 | 色 |
|------|-----|
| メインテキスト | `#294460`（ダークネイビー） |
| サブテキスト | `#3d6080` |
| アクセント | `#5fb8c2`（ティール） |
| 装飾（円・ライン） | `#89d4dc` / `#b8e4ea` |

### スライドパターン

| パターン | 用途 | 含まれるサンプル |
|---------|------|---------------|
| 表紙 | タイトルページ | generate_demo.js |
| 目次 | 番号サークル付きリスト | generate_demo.js |
| テキスト | ビジョン・ミッション等 | generate_demo.js |
| アイコン付き箇条書き | 事業内容・特徴紹介 | generate_demo.js |
| テーブル | 会社概要・比較表 | generate_demo.js |
| 見出し階層（H1/H2/H3） | 構造化コンテンツ | generate_sample_heading_infographic.js |
| KPI / 数値ハイライト | データ・統計 | generate_sample_heading_infographic.js |
| プロセスフロー | 手順・ステップ | generate_sample_heading_infographic.js |

---

## 自分のスライドを作るには

1. `generate_demo.js` をコピーして新しいファイルを作る
2. テキスト・データを書き換える
3. `node your_file.js` で実行
4. `outputs/` に生成された `.pptx` を確認

```javascript
// 例: タイトルを変えるだけでオリジナル表紙に
slide1.addText("あなたのタイトル", {
  x: CX, y: 2.7, w: CW, h: 1.2,
  fontSize: 38, bold: true, color: "294460",
  align: "center", valign: "middle",
  fontFace: "Noto Sans JP",
});
```

---

## 必要な環境

- [Node.js](https://nodejs.org/) v18 以上
- フォント: [Noto Sans JP](https://fonts.google.com/noto/specimen/Noto+Sans+JP)（システムにインストール推奨）

---

## ライセンス

MIT
