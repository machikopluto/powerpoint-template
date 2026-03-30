const PptxGenJS = require("pptxgenjs");
const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5 (16:9)

const FONT = "Noto Sans JP";
const C = {
  primary: "294460",
  medium: "3d6080",
  light: "7a96ae",
  teal: "5fb8c2",
  lightTeal: "89d4dc",
  circleBg: "b8e4ea",
  white: "FFFFFF",
  dotLine: "89d4dc",
};

// レイアウト定数
const CARD = { x: 0.4, y: 0.25, w: 12.53, h: 7.0, radius: 0.15 };
const PAD = 0.4; // カード内パディング
const CX = CARD.x + PAD;          // コンテンツ開始X = 0.8
const CW = CARD.w - PAD * 2;      // コンテンツ幅 = 11.73

// ============================================================
// 共通コンポーネント
// ============================================================

function addBaseLayout(slide) {
  slide.addImage({
    path: "assets/page-background.png",
    x: 0, y: 0, w: 13.33, h: 7.5,
  });
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: CARD.x, y: CARD.y, w: CARD.w, h: CARD.h,
    fill: { color: C.white },
    line: { type: "none" },
    rectRadius: CARD.radius,
    shadow: { type: "outer", blur: 4, offset: 1, color: "000000", opacity: 0.06 },
  });
}

function addDotLine(slide, x, y, w) {
  slide.addShape(pres.shapes.LINE, {
    x: x, y: y, w: w, h: 0,
    line: { color: C.dotLine, width: 1.5, dashType: "dot" },
  });
}

function addCardTitle(slide, title) {
  slide.addText(title, {
    x: CX, y: 0.55, w: CW, h: 0.8,
    fontSize: 26, bold: true, color: C.primary,
    align: "center", valign: "middle",
    fontFace: FONT, charSpacing: 8,
  });
  addDotLine(slide, 4.67, 1.35, 4.0);
}

function addNumberCircle(slide, number, x, y, size = 0.45) {
  slide.addShape(pres.shapes.OVAL, {
    x: x, y: y, w: size, h: size,
    fill: { color: C.circleBg },
    line: { type: "none" },
  });
  slide.addText(String(number).padStart(2, "0"), {
    x: x, y: y, w: size, h: size,
    fontSize: 11, bold: true, color: C.white,
    align: "center", valign: "middle",
    fontFace: FONT,
  });
}

// ============================================================
// スライド1: パターンA（表紙）
// ============================================================
const slide1 = pres.addSlide();

slide1.addImage({
  path: "assets/page-background.png",
  x: 0, y: 0, w: 13.33, h: 7.5,
});

slide1.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x: CARD.x, y: CARD.y, w: CARD.w, h: CARD.h,
  fill: { color: C.white },
  line: { type: "none" },
  rectRadius: CARD.radius,
  shadow: { type: "outer", blur: 4, offset: 1, color: "000000", opacity: 0.06 },
});

// 半透明ブロブ（装飾）
slide1.addShape(pres.shapes.OVAL, {
  x: 3.87, y: 1.2, w: 5.6, h: 5.0,
  fill: { color: C.lightTeal, transparency: 88 },
  line: { type: "none" },
});

// サブタイトル（年度）
slide1.addText("2030年度", {
  x: CX, y: 2.0, w: CW, h: 0.6,
  fontSize: 20, bold: true, color: C.teal,
  align: "center", valign: "middle",
  fontFace: FONT,
});

// メインタイトル
slide1.addText("新卒採用会社説明資料", {
  x: CX, y: 2.7, w: CW, h: 1.2,
  fontSize: 38, bold: true, color: C.primary,
  align: "center", valign: "middle",
  fontFace: FONT, charSpacing: 6,
});

// 会社名
slide1.addText("株式会社GRT", {
  x: CX, y: 4.2, w: CW, h: 0.6,
  fontSize: 20, color: C.medium,
  align: "center", valign: "middle",
  fontFace: FONT,
});

// ============================================================
// スライド2: パターンB（目次）
// ============================================================
const slide2 = pres.addSlide();
addBaseLayout(slide2);
addCardTitle(slide2, "目 次");

const tocItems = [
  "会社概要",
  "ビジョンとミッション",
  "事業内容",
  "組織・仕事紹介",
  "制作実績",
  "教育プログラム",
  "参加者へのメッセージ",
  "お問い合わせ情報",
];

// 2カラム目次: CX/CWベースで左右対称に配置
const colHalfW = CW / 2;           // 各列幅 = 5.865
const colLeftX = CX;               // 左列開始 = 0.8
const colRightX = CX + colHalfW;   // 右列開始 = 6.665
const startY = 1.8;
const itemGap = 0.8;
const circleGap = 0.6;             // サークル(0.45) + 余白(0.15)
const tocTextW = colHalfW - circleGap - 0.1; // テキスト幅 = 5.165

tocItems.forEach((item, i) => {
  const col = i < 4 ? 0 : 1;
  const row = i < 4 ? i : i - 4;
  const x = col === 0 ? colLeftX : colRightX;
  const y = startY + row * itemGap;

  addNumberCircle(slide2, i + 1, x, y);
  slide2.addText(item, {
    x: x + circleGap, y: y, w: tocTextW, h: 0.45,
    fontSize: 16, bold: true, color: C.primary,
    valign: "middle",
    fontFace: FONT,
  });
});

// ============================================================
// スライド3: パターンC（ビジョンとミッション）
// ============================================================
const slide3 = pres.addSlide();
addBaseLayout(slide3);
addCardTitle(slide3, "ビジョンとミッション");

slide3.addText("VISION", {
  x: CX, y: 1.8, w: CW, h: 0.5,
  fontSize: 22, bold: true, color: C.teal,
  fontFace: FONT,
});

slide3.addText("クライアントのビジネスを加速させる\n最高のデジタルソリューションを提供する", {
  x: CX, y: 2.4, w: CW, h: 1.0,
  fontSize: 15, color: C.primary,
  lineSpacingMultiple: 1.5,
  fontFace: FONT,
});

slide3.addText("MISSION", {
  x: CX, y: 3.8, w: CW, h: 0.5,
  fontSize: 22, bold: true, color: C.teal,
  fontFace: FONT,
});

slide3.addText("顧客志向のデザインと最新テクノロジーを活用し\n魅力的で効果的なWEBサイトを創造する", {
  x: CX, y: 4.4, w: CW, h: 1.0,
  fontSize: 15, color: C.primary,
  lineSpacingMultiple: 1.5,
  fontFace: FONT,
});

// ============================================================
// スライド4: パターンD（アイコン付き箇条書き）
// ============================================================
const slide4 = pres.addSlide();
addBaseLayout(slide4);
addCardTitle(slide4, "事業内容");

const items = [
  { icon: "assets/icons/009-laptop.png", title: "WEBサイト制作", desc: "コーポレートサイト、ECサイト、LP等のデザイン・開発" },
  { icon: "assets/icons/014-monitor screen.png", title: "UI/UXデザイン", desc: "ユーザー中心設計に基づく、使いやすく美しいインターフェース設計" },
  { icon: "assets/icons/025-setting.png", title: "システム開発", desc: "業務効率化のためのWebアプリケーション・管理システムの構築" },
  { icon: "assets/icons/101-analytics.png", title: "デジタルマーケティング", desc: "SEO、広告運用、アクセス解析によるマーケティング支援" },
];

items.forEach((item, i) => {
  const y = 1.7 + i * 1.15;

  slide4.addShape(pres.shapes.OVAL, {
    x: CX, y: y, w: 0.65, h: 0.65,
    fill: { color: C.circleBg },
    line: { type: "none" },
  });
  slide4.addImage({
    path: item.icon,
    x: CX + 0.13, y: y + 0.13, w: 0.4, h: 0.4,
  });

  slide4.addText(item.title, {
    x: CX + 0.85, y: y, w: CW - 0.85, h: 0.35,
    fontSize: 14, bold: true, color: C.primary,
    fontFace: FONT,
  });

  slide4.addText(item.desc, {
    x: CX + 0.85, y: y + 0.38, w: CW - 0.85, h: 0.35,
    fontSize: 11, color: C.medium,
    fontFace: FONT,
  });
});

// ============================================================
// スライド5: パターンE（テーブル）
// ============================================================
const slide5 = pres.addSlide();
addBaseLayout(slide5);
addCardTitle(slide5, "会社概要");

const tableData = [
  [
    { text: "項目", options: { fill: { color: "e8f4f6" }, bold: true, color: C.primary, fontSize: 11, align: "center", fontFace: FONT } },
    { text: "内容", options: { fill: { color: "e8f4f6" }, bold: true, color: C.primary, fontSize: 11, align: "center", fontFace: FONT } },
  ],
  [
    { text: "会社名", options: { fill: { color: C.white }, color: C.primary, fontSize: 11, fontFace: FONT } },
    { text: "株式会社GRT", options: { fill: { color: C.white }, color: C.primary, fontSize: 11, fontFace: FONT } },
  ],
  [
    { text: "設立", options: { fill: { color: "f8fcfc" }, color: C.primary, fontSize: 11, fontFace: FONT } },
    { text: "2020年4月", options: { fill: { color: "f8fcfc" }, color: C.primary, fontSize: 11, fontFace: FONT } },
  ],
  [
    { text: "代表者", options: { fill: { color: C.white }, color: C.primary, fontSize: 11, fontFace: FONT } },
    { text: "山田 太郎", options: { fill: { color: C.white }, color: C.primary, fontSize: 11, fontFace: FONT } },
  ],
  [
    { text: "所在地", options: { fill: { color: "f8fcfc" }, color: C.primary, fontSize: 11, fontFace: FONT } },
    { text: "東京都渋谷区○○ 1-2-3", options: { fill: { color: "f8fcfc" }, color: C.primary, fontSize: 11, fontFace: FONT } },
  ],
  [
    { text: "従業員数", options: { fill: { color: C.white }, color: C.primary, fontSize: 11, fontFace: FONT } },
    { text: "120名（2030年3月現在）", options: { fill: { color: C.white }, color: C.primary, fontSize: 11, fontFace: FONT } },
  ],
  [
    { text: "事業内容", options: { fill: { color: "f8fcfc" }, color: C.primary, fontSize: 11, fontFace: FONT } },
    { text: "WEBサイト制作、UI/UXデザイン、システム開発", options: { fill: { color: "f8fcfc" }, color: C.primary, fontSize: 11, fontFace: FONT } },
  ],
];

// colW合計 = 3.55 + 8.18 = 11.73 = CW ✓
slide5.addTable(tableData, {
  x: CX, y: 1.6, w: CW,
  colW: [3.55, 8.18],
  border: { pt: 0.5, color: "d0e8ec" },
  rowH: 0.45,
  fontFace: FONT,
});

// ============================================================
// 保存
// ============================================================
const outputPath = "outputs/20260330_新卒採用会社説明資料_デモv2.pptx";
pres.writeFile({ fileName: outputPath }).then(() => {
  console.log(`✅ ${outputPath} を作成しました`);
}).catch(err => {
  console.error("エラー:", err);
});
