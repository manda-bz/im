const PptxGenJS = require('pptxgenjs');

const pptx = new PptxGenJS();

// 名刺サイズ: 91mm × 55mm → インチ換算
const W = 3.583;
const H = 2.165;

pptx.defineLayout({ name: 'BIZCARD', width: W, height: H });
pptx.layout = 'BIZCARD';

const slide = pptx.addSlide();
slide.background = { color: 'FFFFFF' };

// ============================================================
// 左エリア：ロゴ＋会社情報＋連絡先
// ============================================================

// ● 黒丸に「お」
slide.addShape(pptx.ShapeType.ellipse, {
  x: 0.10, y: 0.09, w: 0.31, h: 0.31,
  fill: { color: '1A1A1A' },
  line: { color: '1A1A1A', width: 0 }
});
slide.addText('お', {
  x: 0.10, y: 0.09, w: 0.31, h: 0.31,
  fontSize: 12.5, bold: true, color: 'FFFFFF',
  fontFace: 'MS Gothic',
  align: 'center', valign: 'middle',
  margin: 0
});

// おうちデトックス（ブランド名）
slide.addText('おうちデトックス', {
  x: 0.46, y: 0.09, w: 1.50, h: 0.22,
  fontSize: 13.5, bold: true, color: '1A1A1A',
  fontFace: 'MS Gothic',
  valign: 'middle',
  margin: 0
});

// OUCHI DETOX（英語サブタイトル）
slide.addText('OUCHI  DETOX', {
  x: 0.47, y: 0.29, w: 1.20, h: 0.11,
  fontSize: 5.0, color: '555555',
  fontFace: 'Arial',
  charSpacing: 2,
  margin: 0
});

// 区切り線（ロゴ下）
slide.addShape(pptx.ShapeType.line, {
  x: 0.10, y: 0.48, w: 1.65, h: 0,
  line: { color: 'CCCCCC', width: 0.5 }
});

// 株式会社 おうちデトックス
slide.addText('株式会社 おうちデトックス', {
  x: 0.10, y: 0.52, w: 1.75, h: 0.14,
  fontSize: 7.0, bold: true, color: '1A1A1A',
  fontFace: 'MS Gothic',
  margin: 0
});

// 住所
slide.addText('〒107-0062 港区南青山 6-12-3-205', {
  x: 0.10, y: 0.66, w: 1.80, h: 0.12,
  fontSize: 5.5, color: '1A1A1A',
  fontFace: 'MS Gothic',
  margin: 0
});

// TEL（会社）
slide.addText('☎  03-5544-9090', {
  x: 0.10, y: 0.78, w: 1.50, h: 0.12,
  fontSize: 5.5, color: '1A1A1A',
  fontFace: 'MS Gothic',
  margin: 0
});

// 空白スペース
// 携帯（アイコン代替：◎）
slide.addText('◎  090-4065-5033', {
  x: 0.10, y: 1.00, w: 1.60, h: 0.13,
  fontSize: 5.5, color: '1A1A1A',
  fontFace: 'MS Gothic',
  margin: 0
});

// メール（アイコン代替：✉）
slide.addText('✉  c.morita@ouchi-detox.com', {
  x: 0.10, y: 1.13, w: 1.80, h: 0.13,
  fontSize: 5.5, color: '1A1A1A',
  fontFace: 'Arial',
  margin: 0
});

// WEB（アイコン代替：□）
slide.addText('□  https://ouchi-detox.com', {
  x: 0.10, y: 1.26, w: 1.80, h: 0.13,
  fontSize: 5.5, color: '1A1A1A',
  fontFace: 'Arial',
  margin: 0
});

// ============================================================
// 右エリア：役職・氏名
// ============================================================

// 整理収納アドバイザー
slide.addText('整理収納アドバイザー', {
  x: 1.92, y: 0.38, w: 1.60, h: 0.15,
  fontSize: 6.5, color: '1A1A1A',
  fontFace: 'MS Gothic',
  margin: 0
});

// 森田　千秋（大きな名前）
slide.addText('森田　千秋', {
  x: 1.82, y: 0.53, w: 1.75, h: 0.50,
  fontSize: 25, bold: true, color: '1A1A1A',
  fontFace: 'MS Gothic',
  valign: 'middle',
  margin: 0
});

// CHIAKI MORITA
slide.addText('CHIAKI   MORITA', {
  x: 1.92, y: 1.03, w: 1.60, h: 0.15,
  fontSize: 7.0, color: '1A1A1A',
  fontFace: 'Arial',
  charSpacing: 1.5,
  margin: 0
});

// ============================================================
// 下部ストリップ：グレー帯＋インテリア雰囲気の装飾
// ============================================================

// グレー帯
slide.addShape(pptx.ShapeType.rect, {
  x: 0, y: 1.65, w: W, h: H - 1.65,
  fill: { color: 'DEDEDE' },
  line: { color: 'DEDEDE', width: 0 }
});

// 上境界線
slide.addShape(pptx.ShapeType.line, {
  x: 0, y: 1.65, w: W, h: 0,
  line: { color: 'AAAAAA', width: 0.75 }
});

// 帯内の区切り線（棚・仕切りのイメージ）
const stripY = 1.65;
const stripH = H - 1.65; // 約0.515"

// 縦の仕切り線（棚板のイメージ）
const dividers = [0.42, 0.90, 1.25, 1.75, 2.18, 2.65, 3.05];
dividers.forEach(xPos => {
  slide.addShape(pptx.ShapeType.rect, {
    x: xPos, y: stripY + 0.03, w: 0.015, h: stripH - 0.06,
    fill: { color: '999999' },
    line: { color: '999999', width: 0 }
  });
});

// 棚板（水平線・セル内アイテム）
// 左端：バスケット風（縦線多め）
for (let i = 0; i < 4; i++) {
  slide.addShape(pptx.ShapeType.rect, {
    x: 0.07 + i * 0.07, y: stripY + 0.07, w: 0.03, h: stripH - 0.12,
    fill: { color: 'AAAAAA' },
    line: { color: 'AAAAAA', width: 0 }
  });
}

// 水平棚板（中段）
slide.addShape(pptx.ShapeType.line, {
  x: 0.48, y: stripY + stripH * 0.5, w: 0.36, h: 0,
  line: { color: '888888', width: 0.75 }
});

// 小物風の矩形（本・ファイル）
[1.30, 1.42, 1.54, 1.62].forEach((xp, i) => {
  slide.addShape(pptx.ShapeType.rect, {
    x: xp, y: stripY + 0.06 + (i % 2) * 0.05, w: 0.07, h: stripH - 0.12 - (i % 2) * 0.05,
    fill: { color: '989898' },
    line: { color: '989898', width: 0 }
  });
});

// 右端：椅子シルエット（簡易）
// 背もたれ
slide.addShape(pptx.ShapeType.rect, {
  x: 3.25, y: stripY + 0.04, w: 0.22, h: 0.18,
  fill: { color: '1A1A1A' },
  line: { color: '1A1A1A', width: 0 }
});
// 座面
slide.addShape(pptx.ShapeType.rect, {
  x: 3.22, y: stripY + 0.24, w: 0.26, h: 0.07,
  fill: { color: '1A1A1A' },
  line: { color: '1A1A1A', width: 0 }
});
// 左脚
slide.addShape(pptx.ShapeType.rect, {
  x: 3.24, y: stripY + 0.31, w: 0.04, h: 0.16,
  fill: { color: '1A1A1A' },
  line: { color: '1A1A1A', width: 0 }
});
// 右脚
slide.addShape(pptx.ShapeType.rect, {
  x: 3.41, y: stripY + 0.31, w: 0.04, h: 0.16,
  fill: { color: '1A1A1A' },
  line: { color: '1A1A1A', width: 0 }
});

// ============================================================
// 右下：椅子シルエット（カード本体）
// ============================================================
// 背もたれ
slide.addShape(pptx.ShapeType.rect, {
  x: 3.15, y: 1.20, w: 0.28, h: 0.25,
  fill: { color: '222222' },
  line: { color: '222222', width: 0 }
});
// 座面
slide.addShape(pptx.ShapeType.rect, {
  x: 3.10, y: 1.45, w: 0.36, h: 0.08,
  fill: { color: '222222' },
  line: { color: '222222', width: 0 }
});
// 左脚
slide.addShape(pptx.ShapeType.rect, {
  x: 3.12, y: 1.53, w: 0.05, h: 0.10,
  fill: { color: '222222' },
  line: { color: '222222', width: 0 }
});
// 右脚
slide.addShape(pptx.ShapeType.rect, {
  x: 3.40, y: 1.53, w: 0.05, h: 0.10,
  fill: { color: '222222' },
  line: { color: '222222', width: 0 }
});

// ============================================================
// 出力
// ============================================================
const outPath = 'C:/Users/yosuk/OneDrive/デスクトップ/名刺_森田千秋.pptx';

pptx.writeFile({ fileName: outPath })
  .then(() => console.log('✓ 完成: ' + outPath))
  .catch(err => {
    console.error('Error:', err);
    process.exit(1);
  });
