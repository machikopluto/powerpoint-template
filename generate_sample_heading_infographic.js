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
  h1BandBg: "eaf3ff",
  h1Border: "3d6899",
  h2Highlight: "c5e4f7",
};

// レイアウト定数
const CARD = { x: 0.4, y: 0.25, w: 12.53, h: 7.0, radius: 0.15 };
const PAD = 0.4;
const CX = CARD.x + PAD;     // 0.8
const CW = CARD.w - PAD * 2; // 11.73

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
// 見出し階層コンポーネント
// ============================================================

function addH1(slide, text, y) {
  const x = CX, w = CW, h = 0.55;
  // 背景バンド
  slide.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y, w: w, h: h,
    fill: { color: C.h1BandBg },
    line: { type: "none" },
  });
  // 下線ボーダー（3pt）
  slide.addShape(pres.shapes.LINE, {
    x: x, y: y + h, w: w, h: 0,
    line: { color: C.h1Border, width: 3 },
  });
  // テキスト
  slide.addText(text, {
    x: x + 0.2, y: y, w: w - 0.4, h: h,
    fontSize: 20, bold: true, color: C.primary,
    valign: "middle", fontFace: FONT,
  });
}

function addH2(slide, text, y) {
  const x = CX, textH = 0.45, hlH = 0.15;
  const hlW = Math.min(text.length * 0.22 + 0.4, CW);
  // ハイライト矩形（テキストより先 = Z順で下）
  slide.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y + textH - hlH, w: hlW, h: hlH,
    fill: { color: C.h2Highlight },
    line: { type: "none" },
  });
  // テキスト
  slide.addText(text, {
    x: x, y: y, w: CW, h: textH,
    fontSize: 17, bold: true, color: C.primary,
    valign: "middle", fontFace: FONT,
  });
}

function addH3(slide, text, y) {
  const x = CX, h = 0.4;
  // 左ティールバー
  slide.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y + 0.04, w: 0.06, h: h - 0.08,
    fill: { color: C.teal },
    line: { type: "none" },
  });
  // テキスト
  slide.addText(text, {
    x: x + 0.2, y: y, w: CW - 0.2, h: h,
    fontSize: 15, bold: true, color: C.medium,
    valign: "middle", fontFace: FONT,
  });
}

// indent: 左右対称インデント（デフォルト0.3）
function addBodyText(slide, text, y, h, indent = 0.3) {
  slide.addText(text, {
    x: CX + indent, y: y, w: CW - indent * 2, h: h,
    fontSize: 13, color: C.primary,
    lineSpacingMultiple: 1.5,
    fontFace: FONT,
  });
}

// ============================================================
// インフォグラフィックコンポーネント
// ============================================================

function addStatsKPI(slide, stats) {
  const count = stats.length;
  const colW = CW / count;
  const circleSize = 1.3;
  const startY = 2.2;
  stats.forEach((s, i) => {
    const cx = CX + colW * i + (colW - circleSize) / 2;
    // ティール円
    slide.addShape(pres.shapes.OVAL, {
      x: cx, y: startY, w: circleSize, h: circleSize,
      fill: { color: C.circleBg },
      line: { type: "none" },
    });
    // 大数値
    slide.addText(s.value, {
      x: cx, y: startY, w: circleSize, h: circleSize,
      fontSize: 32, bold: true, color: C.primary,
      align: "center", valign: "middle", fontFace: FONT,
    });
    // ラベル
    slide.addText(s.label, {
      x: CX + colW * i, y: startY + circleSize + 0.25, w: colW, h: 0.4,
      fontSize: 14, bold: true, color: C.primary,
      align: "center", valign: "middle", fontFace: FONT,
    });
    // 説明
    if (s.desc) {
      slide.addText(s.desc, {
        x: CX + colW * i + 0.15, y: startY + circleSize + 0.7, w: colW - 0.3, h: 0.6,
        fontSize: 11, color: C.medium,
        align: "center", valign: "top", fontFace: FONT,
      });
    }
  });
}

function addProcessFlow(slide, steps) {
  const count = steps.length;
  const colW = CW / count;
  const circleSize = 0.7;
  const startY = 2.4;
  steps.forEach((step, i) => {
    const cx = CX + colW * i + (colW - circleSize) / 2;
    // 番号サークル
    slide.addShape(pres.shapes.OVAL, {
      x: cx, y: startY, w: circleSize, h: circleSize,
      fill: { color: C.teal },
      line: { type: "none" },
    });
    slide.addText(String(i + 1).padStart(2, "0"), {
      x: cx, y: startY, w: circleSize, h: circleSize,
      fontSize: 18, bold: true, color: C.white,
      align: "center", valign: "middle", fontFace: FONT,
    });
    // 矢印コネクタ（最後以外）
    if (i < count - 1) {
      const ax = cx + circleSize + 0.08;
      const nextCx = CX + colW * (i + 1) + (colW - circleSize) / 2;
      const aw = nextCx - ax - 0.08;
      slide.addShape(pres.shapes.LINE, {
        x: ax, y: startY + circleSize / 2, w: aw, h: 0,
        line: { color: C.lightTeal, width: 2, endArrowType: "triangle" },
      });
    }
    // STEP ラベル（サークル直下）
    slide.addText("STEP " + (i + 1), {
      x: CX + colW * i, y: startY + circleSize + 0.15, w: colW, h: 0.3,
      fontSize: 10, bold: true, color: C.teal,
      align: "center", valign: "middle", fontFace: FONT,
    });
    // メインラベル
    slide.addText(step.label, {
      x: CX + colW * i, y: startY + circleSize + 0.45, w: colW, h: 0.35,
      fontSize: 14, bold: true, color: C.primary,
      align: "center", valign: "middle", fontFace: FONT,
    });
    // 説明
    if (step.desc) {
      slide.addText(step.desc, {
        x: CX + colW * i + 0.1, y: startY + circleSize + 0.8, w: colW - 0.2, h: 0.8,
        fontSize: 11, color: C.medium,
        align: "center", valign: "top", fontFace: FONT,
      });
    }
  });
}

// ============================================================
// スライド1: 表紙（パターンA）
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

// 装飾ブロブ
slide1.addShape(pres.shapes.OVAL, {
  x: 3.87, y: 1.2, w: 5.6, h: 5.0,
  fill: { color: C.lightTeal, transparency: 88 },
  line: { type: "none" },
});

// サブタイトル
slide1.addText("2026年度 研修資料", {
  x: CX, y: 2.0, w: CW, h: 0.6,
  fontSize: 20, bold: true, color: C.teal,
  align: "center", valign: "middle", fontFace: FONT,
});

// メインタイトル
slide1.addText("効果的なプレゼンテーション術", {
  x: CX, y: 2.7, w: CW, h: 1.2,
  fontSize: 38, bold: true, color: C.primary,
  align: "center", valign: "middle", fontFace: FONT, charSpacing: 6,
});

// 組織名
slide1.addText("スキルアップ研修シリーズ", {
  x: CX, y: 4.2, w: CW, h: 0.6,
  fontSize: 20, color: C.medium,
  align: "center", valign: "middle", fontFace: FONT,
});

// ============================================================
// スライド2: 目次（パターンB）
// ============================================================
const slide2 = pres.addSlide();
addBaseLayout(slide2);
addCardTitle(slide2, "目 次");

const tocItems = [
  "プレゼンの基本原則",
  "見出しデザインの階層",
  "データで語る技術",
  "伝わるプロセス設計",
  "まとめ",
];

const tocStartY = 1.8;
const tocGap = 0.75;
// 目次ブロックをカード中央に配置
const tocBlockW = 6.0;  // サークル(0.45) + gap(0.2) + テキスト(5.35)
const tocOffsetX = CX + (CW - tocBlockW) / 2; // 左右対称の中央揃え
const tocCircleX = tocOffsetX;
const tocTextX = tocOffsetX + 0.65;
const tocTextW = tocBlockW - 0.65;

tocItems.forEach((item, i) => {
  const y = tocStartY + i * tocGap;
  addNumberCircle(slide2, i + 1, tocCircleX, y);
  slide2.addText(item, {
    x: tocTextX, y: y, w: tocTextW, h: 0.45,
    fontSize: 16, bold: true, color: C.primary,
    valign: "middle", fontFace: FONT,
  });
});

// ============================================================
// スライド3: 見出し階層デモ
// ============================================================
const slide3 = pres.addSlide();
addBaseLayout(slide3);
addCardTitle(slide3, "見出しデザインの階層");

// H1
addH1(slide3, "1. スライドの構造化", 1.7);
addBodyText(slide3,
  "情報を階層的に整理することで、聴衆の理解を促進します。\n見出しレベルごとにデザインを変えることで、視覚的な優先度を明確にします。",
  2.35, 0.65, 0.3
);

// H2
addH2(slide3, "効果的な見出しの使い方", 3.2);
addBodyText(slide3,
  "H1は大セクション、H2はサブトピック、H3は補足ポイントに使い分けます。\n色と装飾の強弱で、自然な読み順をガイドできます。",
  3.75, 0.65, 0.3
);

// H3
addH3(slide3, "ポイント：一貫性を保つ", 4.6);
addBodyText(slide3,
  "同じレベルの見出しには同じスタイルを適用し、スライド全体で統一感を出しましょう。",
  5.05, 0.45, 0.3
);

// ============================================================
// スライド4: Stats/KPI（パターンF）
// ============================================================
const slide4 = pres.addSlide();
addBaseLayout(slide4);
addCardTitle(slide4, "データで語る技術");

addStatsKPI(slide4, [
  { value: "92%", label: "視覚的情報の記憶率", desc: "テキストのみの場合は\nわずか10%にとどまる" },
  { value: "8秒", label: "聴衆の集中持続時間", desc: "最初の印象が\nその後の理解を左右する" },
  { value: "3つ", label: "理想的なキーポイント数", desc: "多すぎる情報は\n記憶に残らない" },
]);

// ============================================================
// スライド5: プロセスフロー（パターンG）
// ============================================================
const slide5 = pres.addSlide();
addBaseLayout(slide5);
addCardTitle(slide5, "伝わるプロセス設計");

addProcessFlow(slide5, [
  { label: "調査", desc: "聴衆のニーズと\n期待値を把握する" },
  { label: "構成", desc: "ストーリーラインを\n論理的に設計する" },
  { label: "作成", desc: "視覚的にわかりやすく\nデザインする" },
  { label: "練習", desc: "リハーサルで\n磨き上げる" },
]);

// ============================================================
// 保存
// ============================================================
const outputPath = "outputs/20260330_効果的なプレゼンテーション術.pptx";
pres.writeFile({ fileName: outputPath }).then(() => {
  console.log(`${outputPath} を作成しました`);
}).catch(err => {
  console.error("エラー:", err);
});
