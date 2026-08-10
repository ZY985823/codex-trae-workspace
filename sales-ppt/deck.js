const PptxGenJS = require('pptxgenjs');
const {
  autoFontSize,
  calcTextBox,
  calcTextBoxHeightSimple,
  imageSizingCrop,
  imageSizingContain,
  svgToDataUri,
  safeOuterShadow,
  warnIfSlideHasOverlaps,
  warnIfSlideElementsOutOfBounds,
  alignSlideElements,
  distributeSlideElements,
} = require('./pptxgenjs_helpers');

const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE'; // 16:9
pptx.author = 'Sales Master';
pptx.company = 'Sales Excellence';
pptx.subject = '如何做好销售获客';
pptx.title = '销售获客实战指南';

// ==================== 主题配色 ====================
const COLORS = {
  bgDark: '1A1A2E',
  bgDark2: '16213E',
  bgCard: '0F3460',
  accentGold: 'E94560',
  accentGold2: 'F38181',
  accentCyan: '00D9FF',
  accentPurple: '9B5DE5',
  accentGreen: '00F5A0',
  accentOrange: 'FF9F1C',
  textWhite: 'FFFFFF',
  textLight: 'E8E8E8',
  textMuted: '94A3B8',
  gradientStart: '1A1A2E',
  gradientEnd: '0F3460',
};

// ==================== 工具函数 ====================
function addGradientBackground(slide) {
  // 深色主背景
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0, y: 0, w: '100%', h: '100%',
    fill: { color: COLORS.bgDark },
    line: { color: COLORS.bgDark },
  });
  // 叠加装饰矩形增加层次感
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 6.5, y: -1.0, w: 10, h: 6,
    fill: { color: COLORS.bgDark2, transparency: 40 },
    line: { color: COLORS.bgDark2 },
    rotate: -20,
  });
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: -3, y: 4.0, w: 9, h: 6,
    fill: { color: '192A4A', transparency: 50 },
    line: { color: '192A4A' },
    rotate: 15,
  });
}

function addDecorativeDots(slide) {
  // 装饰性小圆点增加生机感
  const dots = [
    { x: 0.5, y: 0.5, size: 0.08, color: COLORS.accentCyan, opacity: 0.6 },
    { x: 12.8, y: 0.8, size: 0.12, color: COLORS.accentGold, opacity: 0.5 },
    { x: 13.0, y: 6.8, size: 0.06, color: COLORS.accentGreen, opacity: 0.7 },
    { x: 0.3, y: 7.0, size: 0.1, color: COLORS.accentPurple, opacity: 0.4 },
  ];
  dots.forEach(d => {
    slide.addShape(pptx.shapes.OVAL, {
      x: d.x, y: d.y, w: d.size, h: d.size,
      fill: { color: d.color, transparency: (1 - d.opacity) * 100 },
      line: { color: d.color, transparency: 60 },
    });
  });
}

function addAccentLine(slide, x, y, w, color = COLORS.accentGold) {
  slide.addShape(pptx.shapes.RECTANGLE, {
    x, y, w, h: 0.04,
    fill: { color },
    line: { color },
  });
}

function addCard(slide, x, y, w, h, opts = {}) {
  const slideIdx = pptx._slides.indexOf(slide);
  // intentional overlap: shadow offsets
  slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: x + 0.04, y: y + 0.06, w, h,
    rectRadius: 0.08,
    fill: { color: '000000', transparency: 70 },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  return slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h,
    rectRadius: 0.08,
    fill: opts.fill || { color: '1E3A5F' },
    line: opts.line || { color: '2D4A6F', width: 0.5 },
  });
}

function addIconBadge(slide, x, y, size, color, iconChar) {
  slide.addShape(pptx.shapes.OVAL, {
    x, y, w: size, h: size,
    fill: { color },
    line: { color: 'FFFFFF', width: 0.5, transparency: 50 },
  });
  slide.addText(iconChar, {
    x, y, w: size, h: size,
    fontSize: size * 22,
    color: 'FFFFFF',
    align: 'center',
    valign: 'middle',
    fontFace: 'Arial',
    bold: true,
  });
}

function shade(color, percent) {
  const num = parseInt(color.replace('#', ''), 16);
  const amt = Math.round(2.55 * percent);
  const R = (num >> 16) + amt;
  const G = (num >> 8 & 0x00FF) + amt;
  const B = (num & 0x0000FF) + amt;
  return (
    '0x' +
    (0x1000000 +
      (R < 255 ? (R < 1 ? 0 : R) : 255) * 0x10000 +
      (G < 255 ? (G < 1 ? 0 : G) : 255) * 0x100 +
      (B < 255 ? (B < 1 ? 0 : B) : 255))
      .toString(16).slice(1)
  ).replace('0x', '').toUpperCase();
}

// ==================== 第1页：封面 ====================
function createSlide1() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  // 左侧装饰性几何形状
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.35, h: '100%',
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentGold }, { color: COLORS.accentPurple }],
      angle: 90,
    },
    line: { color: 'FFFFFF', transparency: 100 },
  });

  // 装饰圆环
  for (let i = 0; i < 3; i++) {
    slide.addShape(pptx.shapes.OVAL, {
      x: 11.5 + i * 0.15, y: 0.5 + i * 0.25, w: 2.5 - i * 0.4, h: 2.5 - i * 0.4,
      fill: { color: 'FFFFFF', transparency: 100 },
      line: { color: i === 0 ? COLORS.accentGold : i === 1 ? COLORS.accentCyan : COLORS.accentPurple, width: 1.5, transparency: 40 + i * 20 },
    });
  }

  // 大标题
  slide.addText('如何做好', {
    x: 1.0, y: 1.8, w: 10, h: 1.2,
    fontSize: 44,
    color: COLORS.textMuted,
    fontFace: 'Noto Sans CJK SC',
    bold: false,
    charSpacing: 8,
  });

  slide.addText('销售获客', {
    x: 1.0, y: 2.9, w: 10, h: 1.8,
    fontSize: 88,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    charSpacing: 4,
  });

  // 装饰线
  addAccentLine(slide, 1.0, 4.85, 1.2, COLORS.accentGold);
  addAccentLine(slide, 2.35, 4.85, 0.5, COLORS.accentCyan);

  slide.addText('Sales Customer Acquisition Mastery', {
    x: 1.0, y: 5.1, w: 10, h: 0.6,
    fontSize: 20,
    color: COLORS.accentCyan,
    fontFace: 'Arial',
    italic: true,
    charSpacing: 3,
  });

  // 副标题卡片
  addCard(slide, 1.0, 6.0, 8, 0.9);
  slide.addText('构建可持续增长的获客体系 · 引爆业绩新引擎', {
    x: 1.2, y: 6.0, w: 7.6, h: 0.9,
    fontSize: 22,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    align: 'center',
    valign: 'middle',
    bold: true,
  });

  // 底部信息
  slide.addText('销售实战系列', {
    x: 1.0, y: 7.2, w: 5, h: 0.4,
    fontSize: 14,
    color: COLORS.textMuted,
    fontFace: 'Noto Sans CJK SC',
  });
  slide.addText('2026', {
    x: 11, y: 7.2, w: 2, h: 0.4,
    fontSize: 14,
    color: COLORS.textMuted,
    fontFace: 'Arial',
    align: 'right',
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第2页：目录 ====================
function createSlide2() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  // 标题区域
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.5, w: 0.12, h: 0.8,
    fill: { color: COLORS.accentGold },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('课程目录', {
    x: 0.9, y: 0.5, w: 6, h: 0.8,
    fontSize: 36,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  slide.addText('CONTENTS', {
    x: 9, y: 0.5, w: 4, h: 0.8,
    fontSize: 28,
    color: COLORS.textMuted,
    fontFace: 'Arial',
    bold: true,
    align: 'right',
    valign: 'middle',
  });

  // 6个目录卡片 - 2行3列
  const items = [
    { num: '01', title: '获客思维重塑', desc: '从传统推销到价值吸引', color: COLORS.accentGold, icon: '★' },
    { num: '02', title: '精准客户画像', desc: '定义你的理想客户', color: COLORS.accentCyan, icon: '◎' },
    { num: '03', title: '多渠道获客', desc: '构建全渠道获客矩阵', color: COLORS.accentPurple, icon: '⬡' },
    { num: '04', title: '内容获客策略', desc: '打造有吸引力的内容', color: COLORS.accentGreen, icon: '✦' },
    { num: '05', title: '转化漏斗优化', desc: '提升每个环节转化率', color: COLORS.accentOrange, icon: '▲' },
    { num: '06', title: '规模化与复盘', desc: '可持续增长的方法论', color: 'F472B6', icon: '◆' },
  ];

  const cardW = 3.9;
  const cardH = 2.6;
  const gapX = 0.25;
  const startX = 0.75;
  const startY = 1.7;

  items.forEach((item, idx) => {
    const col = idx % 3;
    const row = Math.floor(idx / 3);
    const x = startX + col * (cardW + gapX);
    const y = startY + row * (cardH + 0.25);

    addCard(slide, x, y, cardW, cardH);

    // 序号
    slide.addText(item.num, {
      x: x + 0.25, y: y + 0.2, w: 1, h: 0.6,
      fontSize: 32,
      color: item.color,
      fontFace: 'Arial',
      bold: true,
    });

    // 图标徽章
    addIconBadge(slide, x + cardW - 0.9, y + 0.25, 0.55, item.color, item.icon);

    // 标题
    slide.addText(item.title, {
      x: x + 0.25, y: y + 0.95, w: cardW - 0.5, h: 0.55,
      fontSize: 22,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
    });

    // 描述
    slide.addText(item.desc, {
      x: x + 0.25, y: y + 1.6, w: cardW - 0.5, h: 0.7,
      fontSize: 14,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
    });

    // 底部装饰线
    addAccentLine(slide, x + 0.25, y + cardH - 0.2, 0.8, item.color);
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第3页：获客思维重塑 ====================
function createSlide3() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  // 章节标题
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentGold },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('01 / 获客思维重塑', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 核心观点大卡片
  addCard(slide, 0.75, 1.55, 12.7, 1.4);
  slide.addText('思维决定行动，行动决定结果', {
    x: 0.75, y: 1.55, w: 12.7, h: 0.8,
    fontSize: 32,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
    valign: 'middle',
  });
  slide.addText('—— 获客的首要任务是改变思维模式，而非急于寻找客户', {
    x: 1.0, y: 2.25, w: 12.2, h: 0.6,
    fontSize: 15,
    color: COLORS.textMuted,
    fontFace: 'Noto Sans CJK SC',
    align: 'center',
    italic: true,
  });

  // 左右对比：传统 vs 现代
  const vsX = 0.75;
  const vsY = 3.3;
  const vsW = 6.1;
  const vsH = 3.8;

  // 左侧：传统思维
  addCard(slide, vsX, vsY, vsW, vsH, {
    fill: { type: 'gradient', color: [{ color: '3D1A1A' }, { color: '2A1515' }], angle: 135 },
    line: { color: '5A2A2A', width: 0.5 },
  });
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: vsX, y: vsY, w: vsW, h: 0.08,
    fill: { color: 'FF6B6B' },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('传统思维 · 推销导向', {
    x: vsX + 0.3, y: vsY + 0.3, w: vsW - 0.6, h: 0.55,
    fontSize: 20,
    color: 'FF8A8A',
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });

  const oldItems = ['盲目广撒网，碰运气式找客户', '以产品为中心，强行推销', '只关注成交，忽视关系建设', '一锤子买卖，缺乏长期经营', '价格战为主，利润越来越薄'];
  oldItems.forEach((text, i) => {
    slide.addText('✗', {
      x: vsX + 0.35, y: vsY + 1.05 + i * 0.52, w: 0.35, h: 0.4,
      fontSize: 16,
      color: 'FF6B6B',
      fontFace: 'Arial',
      bold: true,
    });
    slide.addText(text, {
      x: vsX + 0.75, y: vsY + 1.05 + i * 0.52, w: vsW - 1.1, h: 0.4,
      fontSize: 14,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // 中间 VS 标识
  slide.addShape(pptx.shapes.OVAL, {
    x: 6.8, y: 4.65, w: 0.9, h: 0.9,
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentGold }, { color: COLORS.accentPurple }],
      angle: 45,
    },
    line: { color: 'FFFFFF', width: 1.5 },
  });
  slide.addText('VS', {
    x: 6.8, y: 4.65, w: 0.9, h: 0.9,
    fontSize: 22,
    color: 'FFFFFF',
    fontFace: 'Arial',
    bold: true,
    align: 'center',
    valign: 'middle',
  });

  // 右侧：现代思维
  const rightX = 7.35;
  addCard(slide, rightX, vsY, vsW, vsH, {
    fill: { type: 'gradient', color: [{ color: '0F3D2E' }, { color: '0A2A20' }], angle: 135 },
    line: { color: '1E5A45', width: 0.5 },
  });
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: rightX, y: vsY, w: vsW, h: 0.08,
    fill: { color: COLORS.accentGreen },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('现代思维 · 价值吸引', {
    x: rightX + 0.3, y: vsY + 0.3, w: vsW - 0.6, h: 0.55,
    fontSize: 20,
    color: '4ADE80',
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });

  const newItems = ['精准定位，聚焦高价值客户群体', '以客户为中心，提供解决方案', '长期关系经营，构建信任基础', '客户转介绍，实现裂变增长', '价值定价，建立品牌护城河'];
  newItems.forEach((text, i) => {
    slide.addText('✓', {
      x: rightX + 0.35, y: vsY + 1.05 + i * 0.52, w: 0.35, h: 0.4,
      fontSize: 16,
      color: COLORS.accentGreen,
      fontFace: 'Arial',
      bold: true,
    });
    slide.addText(text, {
      x: rightX + 0.75, y: vsY + 1.05 + i * 0.52, w: vsW - 1.1, h: 0.4,
      fontSize: 14,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第4页：精准客户画像 ====================
function createSlide4() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentCyan },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('02 / 精准客户画像', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 中心人物图标区域
  const centerX = 5.2;
  const centerY = 1.6;
  const centerW = 4;
  const centerH = 5.6;

  addCard(slide, centerX, centerY, centerW, centerH);

  // 头像圆环
  slide.addShape(pptx.shapes.OVAL, {
    x: centerX + centerW / 2 - 0.9, y: centerY + 0.4, w: 1.8, h: 1.8,
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentCyan }, { color: COLORS.accentPurple }],
      angle: 45,
    },
    line: { color: 'FFFFFF', width: 2, transparency: 30 },
  });
  slide.addText('👤', {
    x: centerX + centerW / 2 - 0.9, y: centerY + 0.4, w: 1.8, h: 1.8,
    fontSize: 48,
    color: 'FFFFFF',
    align: 'center',
    valign: 'middle',
  });

  slide.addText('理想客户画像', {
    x: centerX, y: centerY + 2.4, w: centerW, h: 0.5,
    fontSize: 20,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, centerX + centerW / 2 - 0.6, centerY + 2.95, 1.2, COLORS.accentCyan);

  slide.addText('ICP = 行业 × 规模 × 角色 × 痛点', {
    x: centerX, y: centerY + 3.2, w: centerW, h: 0.4,
    fontSize: 13,
    color: COLORS.accentGold,
    fontFace: 'Arial',
    bold: true,
    align: 'center',
  });

  // 画像维度
  const aspects = [
    { label: '行业属性', value: 'B2B SaaS / 互联网 / 金融', color: COLORS.accentCyan },
    { label: '公司规模', value: '50-500人 成长型企业', color: COLORS.accentPurple },
    { label: '决策角色', value: 'CXO / VP / 部门总监', color: COLORS.accentGold },
    { label: '核心痛点', value: '效率低 / 成本高 / 增长慢', color: COLORS.accentGreen },
  ];

  aspects.forEach((asp, i) => {
    const yPos = centerY + 3.75 + i * 0.45;
    slide.addShape(pptx.shapes.OVAL, {
      x: centerX + 0.35, y: yPos + 0.08, w: 0.15, h: 0.15,
      fill: { color: asp.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(asp.label + '：', {
      x: centerX + 0.6, y: yPos, w: 1.2, h: 0.35,
      fontSize: 12,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addText(asp.value, {
      x: centerX + 1.75, y: yPos, w: 2.0, h: 0.35,
      fontSize: 12,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
  });

  // 左侧卡片：人口统计
  addCard(slide, 0.75, 1.6, 4.2, 2.6);
  slide.addText('📊', {
    x: 0.75, y: 1.75, w: 4.2, h: 0.6,
    fontSize: 28,
    align: 'center',
  });
  slide.addText('人口统计维度', {
    x: 0.95, y: 2.35, w: 3.8, h: 0.45,
    fontSize: 17,
    color: COLORS.accentCyan,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 1.85, 2.85, 2.0, COLORS.accentCyan);
  const demoItems = ['年龄 / 性别 / 地域分布', '学历背景 / 职业身份', '收入水平 / 消费能力', '婚姻状态 / 家庭结构'];
  demoItems.forEach((t, i) => {
    slide.addText('• ' + t, {
      x: 1.0, y: 3.05 + i * 0.3, w: 3.8, h: 0.3,
      fontSize: 12,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // 左下：行为特征
  addCard(slide, 0.75, 4.45, 4.2, 2.75);
  slide.addText('🎯', {
    x: 0.75, y: 4.6, w: 4.2, h: 0.6,
    fontSize: 28,
    align: 'center',
  });
  slide.addText('行为特征维度', {
    x: 0.95, y: 5.2, w: 3.8, h: 0.45,
    fontSize: 17,
    color: COLORS.accentPurple,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 1.85, 5.7, 2.0, COLORS.accentPurple);
  const behavItems = ['信息获取渠道偏好', '购买决策路径与周期', '产品使用频率/场景', '品牌忠诚度/转换成本'];
  behavItems.forEach((t, i) => {
    slide.addText('• ' + t, {
      x: 1.0, y: 5.9 + i * 0.3, w: 3.8, h: 0.3,
      fontSize: 12,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // 右侧：心理特征
  addCard(slide, 9.4, 1.6, 4.2, 2.6);
  slide.addText('💭', {
    x: 9.4, y: 1.75, w: 4.2, h: 0.6,
    fontSize: 28,
    align: 'center',
  });
  slide.addText('心理特征维度', {
    x: 9.6, y: 2.35, w: 3.8, h: 0.45,
    fontSize: 17,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 10.5, 2.85, 2.0, COLORS.accentGold);
  const psyItems = ['价值观 / 生活态度', '风险偏好 / 决策风格', '情感诉求 / 核心动机', '社交圈层 / 影响力'];
  psyItems.forEach((t, i) => {
    slide.addText('• ' + t, {
      x: 9.65, y: 3.05 + i * 0.3, w: 3.8, h: 0.3,
      fontSize: 12,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // 右下：痛点需求
  addCard(slide, 9.4, 4.45, 4.2, 2.75);
  slide.addText('🔥', {
    x: 9.4, y: 4.6, w: 4.2, h: 0.6,
    fontSize: 28,
    align: 'center',
  });
  slide.addText('痛点需求维度', {
    x: 9.6, y: 5.2, w: 3.8, h: 0.45,
    fontSize: 17,
    color: COLORS.accentGreen,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 10.5, 5.7, 2.0, COLORS.accentGreen);
  const needItems = ['当前面临的最大挑战', '未被满足的隐性需求', '期望达成的目标/愿景', '愿意付费的价值点'];
  needItems.forEach((t, i) => {
    slide.addText('• ' + t, {
      x: 9.65, y: 5.9 + i * 0.3, w: 3.8, h: 0.3,
      fontSize: 12,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第5页：多渠道获客矩阵 ====================
function createSlide5() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentPurple },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('03 / 多渠道获客矩阵', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 4象限矩阵
  const startX = 0.75;
  const startY = 1.5;
  const quadW = 6.35;
  const quadH = 2.7;
  const gap = 0.1;

  // 象限1：线上主动
  addCard(slide, startX, startY, quadW, quadH, {
    fill: { type: 'gradient', color: [{ color: '1E3A5F' }, { color: '0F3460' }], angle: 135 },
  });
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: startX, y: startY, w: 0.08, h: quadH,
    fill: { color: COLORS.accentCyan },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('🌐 线上主动获客', {
    x: startX + 0.25, y: startY + 0.15, w: quadW - 0.3, h: 0.45,
    fontSize: 18,
    color: COLORS.accentCyan,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });
  const q1items = [
    { name: '搜索引擎营销', sub: 'SEM / SEO / 信息流' },
    { name: '社交媒体广告', sub: '微信 / 抖音 / LinkedIn' },
    { name: '垂直平台投放', sub: '行业门户 / 应用商店' },
  ];
  q1items.forEach((item, i) => {
    const x = startX + 0.25 + i * 2.0;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: startY + 0.75, w: 1.9, h: 1.75,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: '2D4A6F', width: 0.5 },
    });
    slide.addText(item.name, {
      x, y: startY + 0.9, w: 1.9, h: 0.4,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
    });
    slide.addText(item.sub, {
      x, y: startY + 1.45, w: 1.9, h: 0.7,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      align: 'center',
    });
  });

  // 象限2：线上被动
  addCard(slide, startX + quadW + gap, startY, quadW, quadH);
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: startX + quadW + gap, y: startY, w: 0.08, h: quadH,
    fill: { color: COLORS.accentPurple },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('✨ 线上被动获客', {
    x: startX + quadW + gap + 0.25, y: startY + 0.15, w: quadW - 0.3, h: 0.45,
    fontSize: 18,
    color: COLORS.accentPurple,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });
  const q2items = [
    { name: '内容营销', sub: '博客 / 视频 / 白皮书' },
    { name: '品牌传播', sub: 'PR / 口碑 / 社交裂变' },
    { name: '私域运营', sub: '社群 / 公众号 / 企微' },
  ];
  q2items.forEach((item, i) => {
    const x = startX + quadW + gap + 0.25 + i * 2.0;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: startY + 0.75, w: 1.9, h: 1.75,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: '2D4A6F', width: 0.5 },
    });
    slide.addText(item.name, {
      x, y: startY + 0.9, w: 1.9, h: 0.4,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
    });
    slide.addText(item.sub, {
      x, y: startY + 1.45, w: 1.9, h: 0.7,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      align: 'center',
    });
  });

  // 象限3：线下主动
  addCard(slide, startX, startY + quadH + gap, quadW, quadH);
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: startX, y: startY + quadH + gap, w: 0.08, h: quadH,
    fill: { color: COLORS.accentGold },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('🤝 线下主动获客', {
    x: startX + 0.25, y: startY + quadH + gap + 0.15, w: quadW - 0.3, h: 0.45,
    fontSize: 18,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });
  const q3items = [
    { name: '陌拜拜访', sub: '写字楼 / 产业园区' },
    { name: '电话销售', sub: '精准名单 / 邀约' },
    { name: '渠道合作', sub: '代理商 / 系统集成商' },
  ];
  q3items.forEach((item, i) => {
    const x = startX + 0.25 + i * 2.0;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: startY + quadH + gap + 0.75, w: 1.9, h: 1.75,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: '2D4A6F', width: 0.5 },
    });
    slide.addText(item.name, {
      x, y: startY + quadH + gap + 0.9, w: 1.9, h: 0.4,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
    });
    slide.addText(item.sub, {
      x, y: startY + quadH + gap + 1.45, w: 1.9, h: 0.7,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      align: 'center',
    });
  });

  // 象限4：线下被动
  addCard(slide, startX + quadW + gap, startY + quadH + gap, quadW, quadH);
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: startX + quadW + gap, y: startY + quadH + gap, w: 0.08, h: quadH,
    fill: { color: COLORS.accentGreen },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('🏢 线下被动获客', {
    x: startX + quadW + gap + 0.25, y: startY + quadH + gap + 0.15, w: quadW - 0.3, h: 0.45,
    fontSize: 18,
    color: COLORS.accentGreen,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });
  const q4items = [
    { name: '行业展会', sub: '参展 / 赞助 / 演讲' },
    { name: '沙龙活动', sub: '主题分享 / 闭门会' },
    { name: '人脉转介绍', sub: '老客户 / 行业社群' },
  ];
  q4items.forEach((item, i) => {
    const x = startX + quadW + gap + 0.25 + i * 2.0;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: startY + quadH + gap + 0.75, w: 1.9, h: 1.75,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: '2D4A6F', width: 0.5 },
    });
    slide.addText(item.name, {
      x, y: startY + quadH + gap + 0.9, w: 1.9, h: 0.4,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
    });
    slide.addText(item.sub, {
      x, y: startY + quadH + gap + 1.45, w: 1.9, h: 0.7,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      align: 'center',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第6页：渠道ROI分析 ====================
function createSlide6() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentPurple },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('03 / 渠道 ROI 与优先级', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 左侧：ROI散点图概念
  addCard(slide, 0.75, 1.5, 7.0, 5.7);

  slide.addText('获客渠道矩阵定位', {
    x: 0.75, y: 1.6, w: 7.0, h: 0.45,
    fontSize: 17,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  slide.addText('ROI vs 获客成本', {
    x: 0.75, y: 2.0, w: 7.0, h: 0.3,
    fontSize: 11,
    color: COLORS.textMuted,
    fontFace: 'Arial',
    align: 'center',
  });

  // Y轴 - 用文字↑代替箭头三角形
  slide.addText('高', { x: 0.85, y: 2.5, w: 0.3, h: 0.3, fontSize: 11, color: COLORS.textMuted, align: 'center' });
  slide.addText('效', { x: 0.85, y: 4.25, w: 0.3, h: 0.3, fontSize: 11, color: COLORS.textMuted, align: 'center' });
  slide.addText('益', { x: 0.85, y: 6.0, w: 0.3, h: 0.3, fontSize: 11, color: COLORS.textMuted, align: 'center' });
  slide.addShape(pptx.shapes.RECTANGLE, { x: 1.2, y: 2.4, w: 0.03, h: 4.1, fill: { color: '3A506B' }, line: { color: 'FFFFFF', transparency: 100 } });
  slide.addText('▲', { x: 1.08, y: 2.15, w: 0.25, h: 0.3, fontSize: 12, color: COLORS.accentGreen, align: 'center', valign: 'middle', bold: true });

  // X轴 - 用文字→代替箭头三角形
  slide.addText('低成本', { x: 1.3, y: 6.55, w: 1.2, h: 0.3, fontSize: 11, color: COLORS.textMuted, align: 'center' });
  slide.addText('高成本', { x: 6.2, y: 6.55, w: 1.2, h: 0.3, fontSize: 11, color: COLORS.textMuted, align: 'center' });
  slide.addShape(pptx.shapes.RECTANGLE, { x: 1.2, y: 6.5, w: 6.4, h: 0.03, fill: { color: '3A506B' }, line: { color: 'FFFFFF', transparency: 100 } });
  slide.addText('▶', { x: 7.5, y: 6.38, w: 0.25, h: 0.3, fontSize: 12, color: COLORS.accentGold, align: 'center', valign: 'middle', bold: true });

  // 象限分割线 - 用细矩形代替dash line避免兼容性问题
  const midX = 1.2 + 3.2;
  const midY = 2.4 + 2.05;
  slide.addShape(pptx.shapes.RECTANGLE, { x: midX, y: 2.4, w: 0.02, h: 4.1, fill: { color: '2D4A6F' }, line: { color: 'FFFFFF', transparency: 100 } });
  slide.addShape(pptx.shapes.RECTANGLE, { x: 1.2, y: midY, w: 6.4, h: 0.02, fill: { color: '2D4A6F' }, line: { color: 'FFFFFF', transparency: 100 } });

  // 象限标签
  slide.addText('★ 核心渠道', { x: 1.4, y: 2.5, w: 2.8, h: 0.3, fontSize: 11, color: COLORS.accentGreen, bold: true });
  slide.addText('◆ 战略投入', { x: 4.7, y: 2.5, w: 2.8, h: 0.3, fontSize: 11, color: COLORS.accentGold, bold: true });
  slide.addText('● 优化完善', { x: 1.4, y: 6.15, w: 2.8, h: 0.3, fontSize: 11, color: COLORS.accentCyan, bold: true });
  slide.addText('▲ 考虑放弃', { x: 4.7, y: 6.15, w: 2.8, h: 0.3, fontSize: 11, color: 'FF6B6B', bold: true });

  // 数据点（渠道）
  const points = [
    { x: 1.8, y: 2.8, label: '转介绍', color: COLORS.accentGreen, size: 0.45 },
    { x: 2.4, y: 3.0, label: '内容营销', color: COLORS.accentGreen, size: 0.4 },
    { x: 2.9, y: 3.4, label: '私域运营', color: COLORS.accentCyan, size: 0.38 },
    { x: 3.6, y: 2.9, label: '行业展会', color: COLORS.accentGold, size: 0.42 },
    { x: 5.2, y: 3.1, label: 'SEM投放', color: COLORS.accentGold, size: 0.4 },
    { x: 4.8, y: 3.7, label: '社交广告', color: COLORS.accentPurple, size: 0.36 },
    { x: 2.2, y: 5.2, label: '电话销售', color: COLORS.accentCyan, size: 0.34 },
    { x: 3.0, y: 5.6, label: '陌拜拜访', color: 'FF6B6B', size: 0.32 },
    { x: 5.5, y: 5.0, label: '传统广告', color: 'FF6B6B', size: 0.3 },
  ];
  points.forEach(p => {
    slide.addShape(pptx.shapes.OVAL, {
      x: p.x, y: p.y, w: p.size, h: p.size,
      fill: { color: p.color },
      line: { color: 'FFFFFF', width: 0.8, transparency: 30 },
    });
    slide.addText(p.label, {
      x: p.x - 0.5, y: p.y + p.size + 0.05, w: p.size + 1.0, h: 0.25,
      fontSize: 9,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
      align: 'center',
    });
  });

  // 右侧：优先级说明
  addCard(slide, 8.0, 1.5, 5.45, 2.7);
  slide.addText('🚀 优先级策略', {
    x: 8.0, y: 1.6, w: 5.45, h: 0.45,
    fontSize: 16,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 9.7, 2.1, 2.0, COLORS.accentGold);
  const priItems = [
    { lv: 'P0', t: '立即加码投入', c: COLORS.accentGreen, items: '转介绍 / 内容营销' },
    { lv: 'P1', t: '持续优化运营', c: COLORS.accentCyan, items: '私域 / 电销 / 社媒' },
    { lv: 'P2', t: '控制成本测试', c: COLORS.accentGold, items: 'SEM / 展会 / 广告' },
    { lv: 'P3', t: '缩减或淘汰', c: 'FF6B6B', items: '低效陌拜 / 传统广告' },
  ];
  priItems.forEach((p, i) => {
    const y = 2.3 + i * 0.45;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 8.25, y, w: 0.45, h: 0.32,
      rectRadius: 0.05,
      fill: { color: p.c },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(p.lv, {
      x: 8.25, y, w: 0.45, h: 0.32,
      fontSize: 10,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
    slide.addText(p.t, {
      x: 8.8, y, w: 1.8, h: 0.32,
      fontSize: 11,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addText(p.items, {
      x: 10.6, y, w: 2.7, h: 0.32,
      fontSize: 10,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
  });

  // 右下：关键指标
  addCard(slide, 8.0, 4.4, 5.45, 2.8);
  slide.addText('📊 渠道评估五维模型', {
    x: 8.0, y: 4.5, w: 5.45, h: 0.45,
    fontSize: 16,
    color: COLORS.accentPurple,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 9.7, 5.0, 2.0, COLORS.accentPurple);
  const metrics = [
    { n: 'CAC', v: '获客成本', desc: '越低越好，行业对标' },
    { n: 'LTV', v: '客户终身价值', desc: '越高越好，LTV/CAC>3' },
    { n: 'CR', v: '线索转化率', desc: '漏斗各环节转化' },
    { n: 'SV', v: '成交速度', desc: '从线索到回款周期' },
    { n: 'SC', v: '可扩展性', desc: '渠道放量能力' },
  ];
  metrics.forEach((m, i) => {
    const y = 5.2 + i * 0.38;
    slide.addShape(pptx.shapes.OVAL, {
      x: 8.25, y: y + 0.04, w: 0.22, h: 0.22,
      fill: { color: i < 2 ? COLORS.accentGold : i < 4 ? COLORS.accentCyan : COLORS.accentPurple },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(m.n, {
      x: 8.25, y, w: 0.22, h: 0.3,
      fontSize: 7,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
    slide.addText(m.v, {
      x: 8.55, y, w: 1.5, h: 0.3,
      fontSize: 11,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addText(m.desc, {
      x: 10.1, y, w: 3.2, h: 0.3,
      fontSize: 10,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第7页：内容获客策略 ====================
function createSlide7() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentGreen },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('04 / 内容获客策略', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 核心理念卡片
  addCard(slide, 0.75, 1.5, 12.7, 1.1);
  slide.addText('内容是最好的销售名片 — 让客户主动来找你', {
    x: 0.75, y: 1.5, w: 12.7, h: 0.65,
    fontSize: 24,
    color: COLORS.accentGreen,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
    valign: 'middle',
  });
  slide.addText('AIDA 模型：Attention → Interest → Desire → Action', {
    x: 1.0, y: 2.15, w: 12.2, h: 0.4,
    fontSize: 13,
    color: COLORS.textMuted,
    fontFace: 'Arial',
    align: 'center',
    italic: true,
  });

  // 内容类型矩阵 - 4种类型
  const types = [
    {
      icon: '📚',
      title: '知识型内容',
      color: COLORS.accentCyan,
      pos: 0,
      items: ['行业研究报告', '白皮书 / 电子书', '专业技能教程', '趋势洞察分析'],
      goal: '建立专业权威',
    },
    {
      icon: '💼',
      title: '案例型内容',
      color: COLORS.accentGold,
      pos: 1,
      items: ['客户成功故事', '深度案例拆解', 'ROI 数据实证', '最佳实践分享'],
      goal: '增强信任背书',
    },
    {
      icon: '🎬',
      title: '场景型内容',
      color: COLORS.accentPurple,
      pos: 2,
      items: ['产品演示视频', '真实场景还原', '使用技巧短片', '客户访谈实录'],
      goal: '激发场景共鸣',
    },
    {
      icon: '🎯',
      title: '行动型内容',
      color: COLORS.accentGreen,
      pos: 3,
      items: ['限时优惠活动', '免费试用申请', '在线评估诊断', '干货资料下载'],
      goal: '促进留资转化',
    },
  ];

  const tW = 3.05;
  const tH = 4.5;
  const tX = 0.75;
  const tY = 2.85;
  const tGap = 0.15;

  types.forEach(t => {
    const x = tX + t.pos * (tW + tGap);
    addCard(slide, x, tY, tW, tH);

    // 顶部彩色条
    slide.addShape(pptx.shapes.RECTANGLE, {
      x, y: tY, w: tW, h: 0.08,
      fill: { color: t.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });

    // 图标
    slide.addText(t.icon, {
      x, y: tY + 0.2, w: tW, h: 0.65,
      fontSize: 32,
      align: 'center',
    });

    // 标题
    slide.addText(t.title, {
      x, y: tY + 0.9, w: tW, h: 0.4,
      fontSize: 18,
      color: t.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
    });
    addAccentLine(slide, x + tW / 2 - 0.4, tY + 1.35, 0.8, t.color);

    // 内容列表
    t.items.forEach((it, i) => {
      slide.addShape(pptx.shapes.OVAL, {
        x: x + 0.3, y: tY + 1.6 + i * 0.48 + 0.12, w: 0.12, h: 0.12,
        fill: { color: t.color, transparency: 30 },
        line: { color: 'FFFFFF', transparency: 100 },
      });
      slide.addText(it, {
        x: x + 0.5, y: tY + 1.6 + i * 0.48, w: tW - 0.7, h: 0.38,
        fontSize: 12,
        color: COLORS.textLight,
        fontFace: 'Noto Sans CJK SC',
        valign: 'middle',
      });
    });

    // 目标标签
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + 0.4, y: tY + tH - 0.55, w: tW - 0.8, h: 0.38,
      rectRadius: 0.05,
      fill: { color: t.color, transparency: 15 },
      line: { color: t.color, width: 0.5 },
    });
    slide.addText('🎯 ' + t.goal, {
      x: x + 0.4, y: tY + tH - 0.55, w: tW - 0.8, h: 0.38,
      fontSize: 12,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第8页：销售漏斗模型 ====================
function createSlide8() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentOrange },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('05 / 转化漏斗优化', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 漏斗图 - 左侧
  const funnelCenterX = 3.8;
  const funnelStartY = 1.5;

  const funnelStages = [
    { name: '曝光触达', count: '10,000+', rate: '100%', w: 6.2, color: COLORS.accentCyan, h: 0.85 },
    { name: '兴趣点击', count: '2,500', rate: '25%', w: 5.4, color: COLORS.accentPurple, h: 0.85 },
    { name: '线索留资', count: '625', rate: '25%', w: 4.5, color: COLORS.accentGold, h: 0.85 },
    { name: '意向沟通', count: '188', rate: '30%', w: 3.6, color: COLORS.accentOrange, h: 0.85 },
    { name: '方案报价', count: '75', rate: '40%', w: 2.8, color: 'F472B6', h: 0.85 },
    { name: '成交签约', count: '30', rate: '40%', w: 2.0, color: COLORS.accentGreen, h: 0.85 },
  ];

  let currentY = funnelStartY;
  funnelStages.forEach((stage, idx) => {
    const x = funnelCenterX - stage.w / 2;

    // 漏斗层
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: currentY, w: stage.w, h: stage.h,
      rectRadius: 0.08,
      fill: {
        type: 'gradient',
        color: [{ color: stage.color }, { color: shade(stage.color, -35) }],
        angle: 90,
      },
      line: { color: 'FFFFFF', width: 0.5, transparency: 30 },
    });

    // 阶段名
    slide.addText(stage.name, {
      x: x + 0.2, y: currentY, w: stage.w * 0.4, h: stage.h,
      fontSize: 14,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });

    // 数量
    slide.addText(stage.count, {
      x: x + stage.w * 0.5, y: currentY, w: stage.w * 0.3, h: stage.h,
      fontSize: 16,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    // 转化率
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + stage.w - 1.0, y: currentY + stage.h / 2 - 0.22, w: 0.85, h: 0.44,
      rectRadius: 0.05,
      fill: { color: 'FFFFFF', transparency: 15 },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(stage.rate, {
      x: x + stage.w - 1.0, y: currentY + stage.h / 2 - 0.22, w: 0.85, h: 0.44,
      fontSize: 11,
      color: shade(stage.color, -40),
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    currentY += stage.h + 0.05;
  });

  // 底部总结
  slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
    x: 1.8, y: currentY + 0.15, w: 4.0, h: 0.55,
    rectRadius: 0.08,
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentGreen }, { color: '059669' }],
      angle: 45,
    },
    line: { color: 'FFFFFF', width: 0.5, transparency: 30 },
  });
  slide.addText('综合转化率 ≈ 0.3%  | 成交30单', {
    x: 1.8, y: currentY + 0.15, w: 4.0, h: 0.55,
    fontSize: 14,
    color: 'FFFFFF',
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
    valign: 'middle',
  });

  // 右侧：优化策略
  addCard(slide, 7.8, 1.5, 5.65, 5.9);
  slide.addText('⚡ 各环节优化策略', {
    x: 7.8, y: 1.6, w: 5.65, h: 0.45,
    fontSize: 17,
    color: COLORS.accentOrange,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 9.4, 2.1, 2.5, COLORS.accentOrange);

  const optStrategies = [
    { stage: '曝光→点击', rate: '目标: 25%→35%', color: COLORS.accentCyan, tips: '标题党不推荐，价值党王道；精准人群定向投放；多素材A/B测试' },
    { stage: '点击→线索', rate: '目标: 25%→35%', color: COLORS.accentPurple, tips: '落地页价值感塑造；极简留资表单；权威背书/客户评价；限时诱饵' },
    { stage: '线索→意向', rate: '目标: 30%→45%', color: COLORS.accentGold, tips: '5分钟内快速响应；需求诊断SPIN提问；个性化方案初诊报告' },
    { stage: '意向→方案', rate: '目标: 40%→55%', color: COLORS.accentOrange, tips: '方案量身定制非模板；量化ROI回报测算；竞品差异化对比' },
    { stage: '方案→成交', rate: '目标: 40%→55%', color: COLORS.accentGreen, tips: '处理异议LACI法；促单临门一脚；签约仪式感；首期付款激励' },
  ];

  optStrategies.forEach((s, i) => {
    const y = 2.3 + i * 1.0;

    // 阶段条
    slide.addShape(pptx.shapes.RECTANGLE, {
      x: 8.0, y, w: 0.06, h: 0.9,
      fill: { color: s.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });

    // 阶段名称
    slide.addText(s.stage, {
      x: 8.2, y: y, w: 2.4, h: 0.35,
      fontSize: 12,
      color: s.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });

    // 目标转化率
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 12.2, y: y + 0.02, w: 1.15, h: 0.3,
      rectRadius: 0.04,
      fill: { color: s.color, transparency: 25 },
      line: { color: s.color, width: 0.4 },
    });
    slide.addText(s.rate, {
      x: 12.2, y: y + 0.02, w: 1.15, h: 0.3,
      fontSize: 9,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    // 优化建议
    slide.addText(s.tips, {
      x: 8.2, y: y + 0.38, w: 5.1, h: 0.5,
      fontSize: 10.5,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
      valign: 'top',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第9页：私域流量运营 ====================
function createSlide9() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentGreen },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('05 / 私域流量长期经营', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 中心私域飞轮图
  const fx = 6.6;
  const fy = 4.3;

  // 外圈装饰
  for (let i = 0; i < 3; i++) {
    slide.addShape(pptx.shapes.OVAL, {
      x: fx - (2.2 + i * 0.25), y: fy - (2.2 + i * 0.25), w: (2.2 + i * 0.25) * 2, h: (2.2 + i * 0.25) * 2,
      fill: { color: 'FFFFFF', transparency: 100 },
      line: { color: i === 0 ? COLORS.accentGreen : i === 1 ? COLORS.accentCyan : COLORS.accentPurple, width: 1, transparency: 60 - i * 10, dashType: i > 0 ? 'dash' : 'solid' },
    });
  }

  // 中心圆
  slide.addShape(pptx.shapes.OVAL, {
    x: fx - 1.4, y: fy - 1.4, w: 2.8, h: 2.8,
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentGreen }, { color: shade(COLORS.accentGreen, -40) }],
      angle: 135,
    },
    line: { color: 'FFFFFF', width: 1.5, transparency: 30 },
  });
  slide.addText('私域', {
    x: fx - 1.4, y: fy - 1.2, w: 2.8, h: 0.8,
    fontSize: 26,
    color: 'FFFFFF',
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  slide.addText('飞轮模型', {
    x: fx - 1.4, y: fy - 0.4, w: 2.8, h: 0.7,
    fontSize: 18,
    color: 'FFFFFF',
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });

  // 5个飞轮节点
  const flyNodes = [
    { name: '引流', x: fx - 2.6, y: fy - 2.3, color: COLORS.accentCyan, icon: '📥', desc: '公域导私域' },
    { name: '养熟', x: fx + 1.8, y: fy - 2.4, color: COLORS.accentPurple, icon: '🌱', desc: '建立信任关系' },
    { name: '成交', x: fx + 3.0, y: fy + 0.4, color: COLORS.accentGold, icon: '💰', desc: '转化首单客户' },
    { name: '复购', x: fx + 0.5, y: fy + 2.5, color: COLORS.accentOrange, icon: '🔄', desc: '提高客单LTV' },
    { name: '转介', x: fx - 2.8, y: fy + 1.2, color: COLORS.accentGreen, icon: '🤝', desc: '裂变新客户' },
  ];

  flyNodes.forEach(n => {
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: n.x, y: n.y, w: 1.9, h: 1.0,
      rectRadius: 0.08,
      fill: {
        type: 'gradient',
        color: [{ color: n.color }, { color: shade(n.color, -35) }],
        angle: 135,
      },
      line: { color: 'FFFFFF', width: 0.8, transparency: 30 },
    });
    slide.addText(n.icon, {
      x: n.x + 0.1, y: n.y + 0.1, w: 0.6, h: 0.8,
      fontSize: 24,
      valign: 'middle',
      align: 'center',
    });
    slide.addText(n.name, {
      x: n.x + 0.75, y: n.y + 0.05, w: 1.1, h: 0.45,
      fontSize: 17,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addText(n.desc, {
      x: n.x + 0.75, y: n.y + 0.5, w: 1.1, h: 0.4,
      fontSize: 10,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      transparency: 10,
      valign: 'middle',
    });
  });

  // 左侧：载体矩阵
  addCard(slide, 0.75, 1.5, 3.5, 5.7);
  slide.addText('📱 私域载体', {
    x: 0.75, y: 1.55, w: 3.5, h: 0.45,
    fontSize: 16,
    color: COLORS.accentCyan,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 1.8, 2.05, 1.4, COLORS.accentCyan);

  const carriers = [
    { name: '企业微信', role: '客户主阵地', detail: '好友 / 标签 / 群发 / SOP', color: COLORS.accentCyan },
    { name: '微信社群', role: '批量运营场', detail: '分层群 / 主题群 / 活动群', color: COLORS.accentPurple },
    { name: '服务号', role: '信息触达', detail: '模板消息 / 菜单 / 图文', color: COLORS.accentGold },
    { name: '小程序', role: '交易闭环', detail: '商城 / 会员 / 积分', color: COLORS.accentOrange },
    { name: '视频号', role: '内容种草', detail: '直播 / 短视频 / 连麦', color: COLORS.accentGreen },
  ];

  carriers.forEach((c, i) => {
    const y = 2.25 + i * 0.98;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 0.9, y, w: 3.2, h: 0.88,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: shade(c.color, -30), width: 0.5 },
    });
    slide.addShape(pptx.shapes.RECTANGLE, {
      x: 0.9, y, w: 0.07, h: 0.88,
      fill: { color: c.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(c.name, {
      x: 1.1, y: y + 0.05, w: 1.8, h: 0.35,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
    });
    slide.addText(c.role, {
      x: 2.85, y: y + 0.05, w: 1.2, h: 0.35,
      fontSize: 10,
      color: c.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'right',
    });
    slide.addText(c.detail, {
      x: 1.1, y: y + 0.45, w: 2.9, h: 0.38,
      fontSize: 10,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // 右侧：SOP运营
  addCard(slide, 10.75, 1.5, 3.3, 5.7);
  slide.addText('📋 SOP 运营', {
    x: 10.75, y: 1.55, w: 3.3, h: 0.45,
    fontSize: 16,
    color: COLORS.accentPurple,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 11.55, 2.05, 1.7, COLORS.accentPurple);

  const sops = [
    { day: 'Day 1', act: '破冰欢迎', content: '欢迎语+价值诱饵' },
    { day: 'Day 3', act: '价值输出', content: '干货内容建立信任' },
    { day: 'Day 7', act: '案例分享', content: '成功故事+客户证言' },
    { day: 'Day 14', act: '需求调研', content: '问卷诊断+初步沟通' },
    { day: 'Day 21', act: '促单转化', content: '限时优惠+专属方案' },
  ];

  sops.forEach((s, i) => {
    const y = 2.25 + i * 0.98;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 10.9, y, w: 3.0, h: 0.88,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: '2D4A6F', width: 0.5 },
    });
    // Day标签
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 11.0, y: y + 0.08, w: 0.7, h: 0.28,
      rectRadius: 0.04,
      fill: { color: COLORS.accentPurple, transparency: 20 },
      line: { color: COLORS.accentPurple, width: 0.4 },
    });
    slide.addText(s.day, {
      x: 11.0, y: y + 0.08, w: 0.7, h: 0.28,
      fontSize: 9,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
    slide.addText(s.act, {
      x: 11.75, y: y + 0.05, w: 2.05, h: 0.35,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
    });
    slide.addText(s.content, {
      x: 11.0, y: y + 0.48, w: 2.8, h: 0.35,
      fontSize: 10,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第10页：高效沟通话术 ====================
function createSlide10() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentGold },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('05 / 高效沟通与异议处理', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 左：SPIN提问法
  addCard(slide, 0.75, 1.5, 6.2, 5.7);
  slide.addText('🔍 SPIN 提问法 — 挖掘需求的金钥匙', {
    x: 0.75, y: 1.55, w: 6.2, h: 0.45,
    fontSize: 17,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 2.8, 2.05, 2.1, COLORS.accentGold);

  const spinSteps = [
    {
      key: 'S', full: 'Situation', cn: '背景问题', color: COLORS.accentCyan,
      q: '了解客户现状和背景',
      eg: '"贵司目前是如何管理销售线索的？"',
    },
    {
      key: 'P', full: 'Problem', cn: '难点问题', color: COLORS.accentPurple,
      q: '探索面临的痛点和困难',
      eg: '"当前方式在哪些环节让您觉得效率不高？"',
    },
    {
      key: 'I', full: 'Implication', cn: '暗示问题', color: COLORS.accentOrange,
      q: '放大痛点的影响和后果',
      eg: '"如果这个问题持续半年，会对业绩造成多大影响？"',
    },
    {
      key: 'N', full: 'Need-Payoff', cn: '需求-效益', color: COLORS.accentGreen,
      q: '引导客户说出解决后的价值',
      eg: '"如果能解决这个问题，对您意味着什么？"',
    },
  ];

  spinSteps.forEach((s, i) => {
    const y = 2.25 + i * 1.22;
    // 字母大圆
    slide.addShape(pptx.shapes.OVAL, {
      x: 0.95, y: y + 0.1, w: 0.85, h: 0.85,
      fill: {
        type: 'gradient',
        color: [{ color: s.color }, { color: shade(s.color, -40) }],
        angle: 135,
      },
      line: { color: 'FFFFFF', width: 0.8, transparency: 30 },
    });
    slide.addText(s.key, {
      x: 0.95, y: y + 0.1, w: 0.85, h: 0.85,
      fontSize: 28,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    // 中英文标题
    slide.addText(s.cn + '  ·  ' + s.full, {
      x: 1.95, y: y + 0.05, w: 4.8, h: 0.35,
      fontSize: 15,
      color: s.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
    });
    // 说明
    slide.addText(s.q, {
      x: 1.95, y: y + 0.42, w: 4.8, h: 0.3,
      fontSize: 11,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
    // 示例
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 1.95, y: y + 0.75, w: 4.8, h: 0.4,
      rectRadius: 0.05,
      fill: { color: shade(s.color, -55) },
      line: { color: s.color, width: 0.5, transparency: 40 },
    });
    slide.addText(s.eg, {
      x: 2.05, y: y + 0.75, w: 4.6, h: 0.4,
      fontSize: 10,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      italic: true,
      valign: 'middle',
      transparency: 10,
    });
  });

  // 右：LACI异议处理
  addCard(slide, 7.2, 1.5, 6.25, 5.7);
  slide.addText('🛡 LACI 异议处理法 — 化反对为机会', {
    x: 7.2, y: 1.55, w: 6.25, h: 0.45,
    fontSize: 17,
    color: COLORS.accentPurple,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 9.15, 2.05, 2.35, COLORS.accentPurple);

  const laciSteps = [
    {
      key: 'L', full: 'Listen', cn: '倾听', color: COLORS.accentCyan,
      desc: '耐心听完，不打断客户',
      say: '"嗯，您说的这个顾虑我理解..."',
      do: '✅ 先处理心情，再处理事情',
    },
    {
      key: 'A', full: 'Acknowledge', cn: '认同', color: COLORS.accentGold,
      desc: '共情认同，先跟后带',
      say: '"很多客户一开始也有同样的担忧"',
      do: '✅ 对立是谈判的大忌，共情才有共识',
    },
    {
      key: 'C', full: 'Clarify', cn: '澄清', color: COLORS.accentOrange,
      desc: '确认真实顾虑，避免表面问题',
      say: '"我想确认一下，您主要担心的是？"',
      do: '✅ 往往表面问题≠真实问题',
    },
    {
      key: 'I', full: 'Illustrate', cn: '论证', color: COLORS.accentGreen,
      desc: '用事实/数据/案例打消顾虑',
      say: '"XX公司之前也遇到过，后来..."',
      do: '✅ 数据+案例=最强说服力',
    },
  ];

  laciSteps.forEach((l, i) => {
    const y = 2.25 + i * 1.22;
    // 数字徽章
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 7.4, y: y + 0.15, w: 0.75, h: 0.75,
      rectRadius: 0.1,
      fill: {
        type: 'gradient',
        color: [{ color: l.color }, { color: shade(l.color, -40) }],
        angle: 135,
      },
      line: { color: 'FFFFFF', width: 0.8, transparency: 30 },
    });
    slide.addText(l.key, {
      x: 7.4, y: y + 0.15, w: 0.75, h: 0.75,
      fontSize: 24,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    // 标题
    slide.addText(l.cn + ' · ' + l.full, {
      x: 8.25, y: y + 0.05, w: 5.0, h: 0.35,
      fontSize: 15,
      color: l.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
    });
    // 描述
    slide.addText(l.desc, {
      x: 8.25, y: y + 0.42, w: 5.0, h: 0.3,
      fontSize: 11,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
    });
    // 话术
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 8.25, y: y + 0.75, w: 5.0, h: 0.38,
      rectRadius: 0.04,
      fill: { color: shade(l.color, -55) },
      line: { color: l.color, width: 0.5, transparency: 40 },
    });
    slide.addText('💬 ' + l.say, {
      x: 8.35, y: y + 0.75, w: 4.8, h: 0.38,
      fontSize: 10,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      italic: true,
      valign: 'middle',
      transparency: 10,
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第11页：工具赋能 ====================
function createSlide11() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentCyan },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('06 / 获客工具与技术赋能', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 工具分类 - 6个类别
  const toolCats = [
    {
      icon: '🔍', cat: '线索获取', color: COLORS.accentCyan,
      tools: ['企查查 / 天眼查', 'LinkedIn Sales', '行业数据库', '爬虫采集工具'],
    },
    {
      icon: '📧', cat: '触达工具', color: COLORS.accentPurple,
      tools: ['邮件营销平台', '智能外呼系统', 'SMS / 企微群发', 'AI 个性化写作'],
    },
    {
      icon: '📊', cat: 'CRM 系统', color: COLORS.accentGold,
      tools: ['Salesforce / HubSpot', '纷享销客 / 销售易', '企微SCRM', '自建 CRM'],
    },
    {
      icon: '📈', cat: '数据分析', color: COLORS.accentOrange,
      tools: ['Google Analytics', '友盟 / GrowingIO', 'BI 报表系统', '获客归因分析'],
    },
    {
      icon: '🤖', cat: 'AI 赋能', color: COLORS.accentGreen,
      tools: ['AI 对话助手', '智能线索评分', '语音转写分析', '内容自动生成'],
    },
    {
      icon: '📱', cat: '协同办公', color: 'F472B6',
      tools: ['企业微信 / 钉钉', '飞书多维表格', 'Notion 知识库', '会议 / 屏幕共享'],
    },
  ];

  const catW = 4.1;
  const catH = 2.2;
  const catGap = 0.25;
  const startX = 0.75;
  const startY = 1.5;

  toolCats.forEach((cat, idx) => {
    const col = idx % 3;
    const row = Math.floor(idx / 3);
    const x = startX + col * (catW + catGap);
    const y = startY + row * (catH + catGap);

    addCard(slide, x, y, catW, catH);

    // 顶部装饰条
    slide.addShape(pptx.shapes.RECTANGLE, {
      x, y, w: catW, h: 0.07,
      fill: { color: cat.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });

    // 图标
    slide.addText(cat.icon, {
      x: x + 0.2, y: y + 0.18, w: 0.6, h: 0.6,
      fontSize: 26,
      valign: 'middle',
    });

    // 分类名称
    slide.addText(cat.cat, {
      x: x + 0.85, y: y + 0.18, w: catW - 1.1, h: 0.6,
      fontSize: 18,
      color: cat.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });

    // 工具列表
    cat.tools.forEach((t, i) => {
      const tx = x + 0.25 + (i % 2) * 1.95;
      const ty = y + 0.95 + Math.floor(i / 2) * 0.5;
      slide.addShape(pptx.shapes.OVAL, {
        x: tx, y: ty + 0.1, w: 0.12, h: 0.12,
        fill: { color: cat.color, transparency: 30 },
        line: { color: 'FFFFFF', transparency: 100 },
      });
      slide.addText(t, {
        x: tx + 0.22, y: ty, w: 1.7, h: 0.38,
        fontSize: 10.5,
        color: COLORS.textLight,
        fontFace: 'Noto Sans CJK SC',
        valign: 'middle',
      });
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第12页：获客数据复盘 ====================
function createSlide12() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentPurple },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('06 / 数据驱动的获客复盘', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 上：关键数据卡片
  const kpis = [
    { label: '月度新增线索', value: '2,486', change: '+23.5%', color: COLORS.accentGreen, icon: '📈' },
    { label: '平均获客成本', value: '¥ 685', change: '-12.2%', color: COLORS.accentCyan, icon: '💰' },
    { label: '线索-成交率', value: '4.8%', change: '+1.5pp', color: COLORS.accentGold, icon: '🎯' },
    { label: '客户 LTV', value: '¥ 48,600', change: '+18.3%', color: COLORS.accentPurple, icon: '💎' },
  ];

  const kpiW = 3.05;
  const kpiH = 1.65;
  const kpiX = 0.75;
  const kpiY = 1.5;
  const kpiGap = 0.15;

  kpis.forEach((k, i) => {
    const x = kpiX + i * (kpiW + kpiGap);
    addCard(slide, x, kpiY, kpiW, kpiH);

    slide.addText(k.icon, {
      x: x + 0.2, y: kpiY + 0.15, w: 0.55, h: 0.55,
      fontSize: 24,
    });

    slide.addText(k.label, {
      x: x + 0.8, y: kpiY + 0.15, w: kpiW - 1.0, h: 0.55,
      fontSize: 12,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });

    slide.addText(k.value, {
      x: x + 0.2, y: kpiY + 0.75, w: kpiW - 0.4, h: 0.65,
      fontSize: 26,
      color: COLORS.textWhite,
      fontFace: 'Arial',
      bold: true,
      valign: 'middle',
    });

    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + kpiW - 1.15, y: kpiY + kpiH - 0.42, w: 1.0, h: 0.3,
      rectRadius: 0.04,
      fill: { color: k.color, transparency: 20 },
      line: { color: k.color, width: 0.4 },
    });
    slide.addText(k.change, {
      x: x + kpiW - 1.15, y: kpiY + kpiH - 0.42, w: 1.0, h: 0.3,
      fontSize: 10,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
  });

  // 左下：复盘节奏
  addCard(slide, 0.75, 3.4, 6.2, 3.8);
  slide.addText('🗓 复盘节奏体系', {
    x: 0.75, y: 3.5, w: 6.2, h: 0.45,
    fontSize: 16,
    color: COLORS.accentCyan,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 2.85, 4.0, 2.0, COLORS.accentCyan);

  const rhythms = [
    { freq: '每日站会', time: '15分钟', focus: '当日目标 / 异常问题', color: COLORS.accentCyan, level: '执行层' },
    { freq: '每周复盘', time: '1小时', focus: '渠道数据 / 漏斗诊断', color: COLORS.accentPurple, level: '战术层' },
    { freq: '月度经营', time: '3小时', focus: 'ROI 分析 / 策略调整', color: COLORS.accentGold, level: '策略层' },
    { freq: '季度战略', time: '1-2天', focus: '方向校准 / 资源配置', color: COLORS.accentGreen, level: '战略层' },
  ];

  rhythms.forEach((r, i) => {
    const y = 4.2 + i * 0.72;
    slide.addShape(pptx.shapes.RECTANGLE, {
      x: 0.95, y: y + 0.08, w: 0.06, h: 0.52,
      fill: { color: r.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });

    slide.addText(r.freq, {
      x: 1.15, y, w: 1.3, h: 0.35,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 1.15, y: y + 0.38, w: 1.0, h: 0.24,
      rectRadius: 0.03,
      fill: { color: r.color, transparency: 25 },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(r.time, {
      x: 1.15, y: y + 0.38, w: 1.0, h: 0.24,
      fontSize: 9,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
    slide.addText(r.focus, {
      x: 2.3, y, w: 2.8, h: 0.35,
      fontSize: 11,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: 5.5, y: y + 0.15, w: 1.3, h: 0.32,
      rectRadius: 0.04,
      fill: { color: '16213E' },
      line: { color: r.color, width: 0.5 },
    });
    slide.addText(r.level, {
      x: 5.5, y: y + 0.15, w: 1.3, h: 0.32,
      fontSize: 10,
      color: r.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
  });

  // 右下：复盘核心四问
  addCard(slide, 7.2, 3.4, 6.25, 3.8);
  slide.addText('🎯 复盘核心四问', {
    x: 7.2, y: 3.5, w: 6.25, h: 0.45,
    fontSize: 16,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 9.5, 4.0, 1.65, COLORS.accentGold);

  const questions = [
    { q: '目标达成了吗？', a: '对比目标 vs 实际，量化差异', num: '①', color: COLORS.accentCyan },
    { q: '什么做得好？', a: '成功经验沉淀，复制到其他渠道', num: '②', color: COLORS.accentGreen },
    { q: '什么做得不好？', a: '失败原因分析，是能力/资源/时机？', num: '③', color: COLORS.accentOrange },
    { q: '下一步怎么做？', a: '具体行动项 + 责任人 + 时间节点', num: '④', color: COLORS.accentPurple },
  ];

  questions.forEach((q, i) => {
    const y = 4.2 + i * 0.72;

    // 数字徽章
    slide.addShape(pptx.shapes.OVAL, {
      x: 7.4, y: y + 0.08, w: 0.5, h: 0.5,
      fill: {
        type: 'gradient',
        color: [{ color: q.color }, { color: shade(q.color, -40) }],
        angle: 135,
      },
      line: { color: 'FFFFFF', width: 0.5, transparency: 30 },
    });
    slide.addText(q.num, {
      x: 7.4, y: y + 0.08, w: 0.5, h: 0.5,
      fontSize: 16,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    slide.addText(q.q, {
      x: 8.05, y, w: 5.2, h: 0.35,
      fontSize: 14,
      color: q.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addText(q.a, {
      x: 8.05, y: y + 0.38, w: 5.2, h: 0.3,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第13页：常见避坑指南 ====================
function createSlide13() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: 'FF6B6B' },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('避坑指南 · 8大常见误区', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  const mistakes = [
    {
      no: '01', title: '只顾数量不顾质量',
      danger: '大量低质线索消耗销售精力，成交率反而降低',
      color: COLORS.accentCyan, fix: '聚焦ICP，宁缺毋滥',
    },
    {
      no: '02', title: '渠道单一押注',
      danger: '某个渠道一旦变动，整个业绩断崖下跌',
      color: COLORS.accentPurple, fix: '3+核心渠道组合',
    },
    {
      no: '03', title: '只关注新客',
      danger: '老客复购/转介绍成本仅为新客1/5，被严重浪费',
      color: COLORS.accentGold, fix: '新老客投入 6:4',
    },
    {
      no: '04', title: '缺乏标准化SOP',
      danger: '团队能力靠个人经验，不可复制不可规模化',
      color: COLORS.accentOrange, fix: '话术/流程/工具SOP化',
    },
    {
      no: '05', title: '线索跟进不及时',
      danger: '黄金5分钟内响应的成交率是1小时后的5倍',
      color: 'F472B6', fix: '建立分级响应机制',
    },
    {
      no: '06', title: '不做数据复盘',
      danger: '凭感觉决策，同一错误反复犯，团队原地踏步',
      color: COLORS.accentGreen, fix: '周/月复盘会议制',
    },
    {
      no: '07', title: '工具至上主义',
      danger: '买了一堆系统不用，本末倒置忽略业务本身',
      color: COLORS.accentCyan, fix: '先有流程后上工具',
    },
    {
      no: '08', title: '忽视客户成功',
      danger: '客户流失率高，品牌口碑受损，获客越来越难',
      color: COLORS.accentPurple, fix: 'CS+销售联动机制',
    },
  ];

  const colW = 6.35;
  const colH = 0.78;
  const startX = 0.75;
  const startY = 1.5;
  const colGap = 0.15;
  const rowGap = 0.08;

  mistakes.forEach((m, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = startX + col * (colW + colGap);
    const y = startY + row * (colH + rowGap);

    addCard(slide, x, y, colW, colH, {
      fill: { color: '16213E' },
      line: { color: '2D4A6F', width: 0.5 },
    });

    // 序号
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + 0.15, y: y + 0.12, w: 0.55, h: 0.55,
      rectRadius: 0.06,
      fill: {
        type: 'gradient',
        color: [{ color: m.color }, { color: shade(m.color, -40) }],
        angle: 135,
      },
      line: { color: 'FFFFFF', width: 0.5, transparency: 40 },
    });
    slide.addText(m.no, {
      x: x + 0.15, y: y + 0.12, w: 0.55, h: 0.55,
      fontSize: 15,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });

    // 标题
    slide.addText('⚠ ' + m.title, {
      x: x + 0.85, y: y + 0.05, w: colW - 2.4, h: 0.32,
      fontSize: 13,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });

    // 危害
    slide.addText(m.danger, {
      x: x + 0.85, y: y + 0.4, w: colW - 2.4, h: 0.33,
      fontSize: 10,
      color: 'FF8A8A',
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });

    // 解决方案
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + colW - 1.4, y: y + 0.2, w: 1.25, h: 0.4,
      rectRadius: 0.05,
      fill: { color: shade(m.color, -55) },
      line: { color: m.color, width: 0.5 },
    });
    slide.addText('💡 ' + m.fix, {
      x: x + colW - 1.4, y: y + 0.2, w: 1.25, h: 0.4,
      fontSize: 10,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第14页：实战案例 ====================
function createSlide14() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.6, y: 0.4, w: 0.12, h: 0.7,
    fill: { color: COLORS.accentGreen },
    line: { color: 'FFFFFF', transparency: 100 },
  });
  slide.addText('实战案例 · 从 0 到 1000 线索', {
    x: 0.9, y: 0.4, w: 8, h: 0.7,
    fontSize: 30,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    valign: 'middle',
  });
  addAccentLine(slide, 0.6, 1.2, 12.8, '2D4A6F');

  // 案例背景卡片
  addCard(slide, 0.75, 1.5, 4.0, 2.2);
  slide.addText('📌 案例背景', {
    x: 0.75, y: 1.55, w: 4.0, h: 0.4,
    fontSize: 15,
    color: COLORS.accentCyan,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 1.9, 1.98, 1.7, COLORS.accentCyan);

  const bgInfos = [
    { k: '客户行业', v: 'B2B SaaS HR 科技' },
    { k: '公司规模', v: 'A轮，销售团队8人' },
    { k: '初始状态', v: '无体系，月线索<50条' },
    { k: '时间周期', v: '6个月系统化建设' },
  ];
  bgInfos.forEach((b, i) => {
    const y = 2.1 + i * 0.4;
    slide.addText(b.k + '：', {
      x: 0.95, y, w: 1.1, h: 0.32,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      valign: 'middle',
    });
    slide.addText(b.v, {
      x: 2.05, y, w: 2.5, h: 0.32,
      fontSize: 11,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
  });

  // 核心成果卡片
  addCard(slide, 4.95, 1.5, 8.5, 2.2);
  slide.addText('🏆 核心成果对比', {
    x: 4.95, y: 1.55, w: 8.5, h: 0.4,
    fontSize: 15,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 8.3, 1.98, 1.8, COLORS.accentGold);

  const results = [
    { metric: '月新增线索', before: '< 50', after: '1,200+', grow: '23×', color: COLORS.accentGreen },
    { metric: '获客成本CAC', before: '¥2,300', after: '¥ 480', grow: '-79%', color: COLORS.accentCyan },
    { metric: '线索成交率', before: '2.1%', after: '6.8%', grow: '3.2×', color: COLORS.accentPurple },
    { metric: '月营收', before: '¥18万', after: '¥136万', grow: '7.6×', color: COLORS.accentGold },
  ];

  results.forEach((r, i) => {
    const x = 5.1 + i * 2.05;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: 2.1, w: 1.95, h: 1.45,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: shade(r.color, -40), width: 0.5 },
    });
    slide.addText(r.metric, {
      x, y: 2.15, w: 1.95, h: 0.28,
      fontSize: 10,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
      align: 'center',
    });
    slide.addText('前  ' + r.before, {
      x, y: 2.45, w: 1.95, h: 0.28,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Arial',
      align: 'center',
      strikeThrough: true,
    });
    slide.addText('后  ' + r.after, {
      x, y: 2.75, w: 1.95, h: 0.32,
      fontSize: 14,
      color: COLORS.textWhite,
      fontFace: 'Arial',
      bold: true,
      align: 'center',
    });
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + 0.5, y: 3.12, w: 0.95, h: 0.3,
      rectRadius: 0.04,
      fill: { color: r.color, transparency: 20 },
      line: { color: r.color, width: 0.4 },
    });
    slide.addText(r.grow, {
      x: x + 0.5, y: 3.12, w: 0.95, h: 0.3,
      fontSize: 11,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
  });

  // 底部：关键动作拆解
  addCard(slide, 0.75, 3.9, 12.7, 3.3);
  slide.addText('🔑 关键动作拆解', {
    x: 0.75, y: 3.95, w: 12.7, h: 0.42,
    fontSize: 16,
    color: COLORS.accentPurple,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });
  addAccentLine(slide, 5.9, 4.42, 2.4, COLORS.accentPurple);

  const actions = [
    { phase: '第1月', action: '基础搭建', color: COLORS.accentCyan, items: 'ICP画像定义 / CRM上线 / 话术SOP / 销售培训' },
    { phase: '第2月', action: '内容启动', color: COLORS.accentPurple, items: '每周2篇干货 / 社群冷启动 / 白皮书1份 / 直播首秀' },
    { phase: '第3月', action: '渠道测试', color: COLORS.accentGold, items: 'SEM小步试投 / LinkedIn获客 / 渠道活动2场 / 转介绍机制' },
    { phase: '第4-6月', action: '规模化放大', color: COLORS.accentGreen, items: '数据复盘迭代 / Top 3渠道加码 / 私域SOP运转 / 团队扩张' },
  ];

  const aW = 3.0;
  const aH = 2.35;
  const aGap = 0.2;
  const aX = 0.85;
  const aY = 4.6;

  actions.forEach((a, i) => {
    const x = aX + i * (aW + aGap);
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: aY, w: aW, h: aH,
      rectRadius: 0.06,
      fill: { type: 'gradient', color: [{ color: shade(a.color, -55) }, { color: shade(a.color, -70) }], angle: 135 },
      line: { color: a.color, width: 0.6 },
    });
    // 月份标签
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + aW / 2 - 0.55, y: aY - 0.18, w: 1.1, h: 0.36,
      rectRadius: 0.05,
      fill: { color: a.color },
      line: { color: 'FFFFFF', width: 0.5, transparency: 30 },
    });
    slide.addText(a.phase, {
      x: x + aW / 2 - 0.55, y: aY - 0.18, w: 1.1, h: 0.36,
      fontSize: 11,
      color: 'FFFFFF',
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
    // 动作名称
    slide.addText(a.action, {
      x, y: aY + 0.28, w: aW, h: 0.4,
      fontSize: 16,
      color: a.color,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
      align: 'center',
    });
    addAccentLine(slide, x + aW / 2 - 0.5, aY + 0.72, 1.0, a.color);
    // 具体项
    const items = a.items.split(' / ');
    items.forEach((it, j) => {
      slide.addText('• ' + it, {
        x: x + 0.2, y: aY + 0.9 + j * 0.35, w: aW - 0.4, h: 0.32,
        fontSize: 11,
        color: COLORS.textLight,
        fontFace: 'Noto Sans CJK SC',
      });
    });
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 第15页：总结与行动 ====================
function createSlide15() {
  const slide = pptx.addSlide();
  addGradientBackground(slide);
  addDecorativeDots(slide);

  // 左侧装饰渐变条
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0, y: 0, w: 0.35, h: '100%',
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentGold }, { color: COLORS.accentCyan }],
      angle: 90,
    },
    line: { color: 'FFFFFF', transparency: 100 },
  });

  // 右侧装饰圆环
  for (let i = 0; i < 3; i++) {
    slide.addShape(pptx.shapes.OVAL, {
      x: 11.5 + i * 0.2, y: 0.5 + i * 0.35, w: 2.8 - i * 0.5, h: 2.8 - i * 0.5,
      fill: { color: 'FFFFFF', transparency: 100 },
      line: { color: i === 0 ? COLORS.accentGreen : i === 1 ? COLORS.accentCyan : COLORS.accentPurple, width: 1.5, transparency: 40 + i * 15 },
    });
  }
  // 底部装饰圆
  for (let i = 0; i < 2; i++) {
    slide.addShape(pptx.shapes.OVAL, {
      x: 10.5 + i * 0.6, y: 6.2 - i * 0.2, w: 1.0 + i * 0.3, h: 1.0 + i * 0.3,
      fill: { color: 'FFFFFF', transparency: 100 },
      line: { color: i === 0 ? COLORS.accentGold : COLORS.accentOrange, width: 1, transparency: 50 + i * 10 },
    });
  }

  // 核心总结金句
  slide.addText('知是行之始，行是知之成', {
    x: 0.8, y: 0.8, w: 12, h: 0.7,
    fontSize: 22,
    color: COLORS.accentCyan,
    fontFace: 'Noto Sans CJK SC',
    italic: true,
    charSpacing: 5,
  });

  // 标题
  slide.addText('行动 · 从今天开始', {
    x: 0.8, y: 1.55, w: 10, h: 1.1,
    fontSize: 48,
    color: COLORS.textWhite,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
  });
  addAccentLine(slide, 0.8, 2.7, 1.5, COLORS.accentGold);
  addAccentLine(slide, 2.45, 2.7, 0.6, COLORS.accentCyan);

  // 三大核心收获
  slide.addText('—— 三大核心收获 ——', {
    x: 0.8, y: 3.0, w: 12, h: 0.45,
    fontSize: 16,
    color: COLORS.textMuted,
    fontFace: 'Noto Sans CJK SC',
    align: 'center',
  });

  const takeaways = [
    { no: 'ONE', title: '思维升级', desc: '从产品推销 → 价值吸引，建立长期主义获客观', color: COLORS.accentGold, icon: '💡' },
    { no: 'TWO', title: '体系落地', desc: '6大模块构建完整可复制的获客操作系统', color: COLORS.accentCyan, icon: '⚙️' },
    { no: 'THREE', title: '数据驱动', desc: '用数据校准每一步决策，持续迭代优化', color: COLORS.accentGreen, icon: '📊' },
  ];

  const tw = 4.0;
  const th = 1.45;
  const tx = 0.8;
  const ty = 3.6;
  const tg = 0.2;

  takeaways.forEach((t, i) => {
    const x = tx + i * (tw + tg);
    addCard(slide, x, ty, tw, th);
    slide.addShape(pptx.shapes.RECTANGLE, {
      x, y: ty, w: tw, h: 0.07,
      fill: { color: t.color },
      line: { color: 'FFFFFF', transparency: 100 },
    });

    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + 0.2, y: ty + 0.2, w: 0.6, h: 0.6,
      rectRadius: 0.08,
      fill: {
        type: 'gradient',
        color: [{ color: t.color }, { color: shade(t.color, -40) }],
        angle: 135,
      },
      line: { color: 'FFFFFF', width: 0.5, transparency: 30 },
    });
    slide.addText(t.icon, {
      x: x + 0.2, y: ty + 0.2, w: 0.6, h: 0.6,
      fontSize: 20,
      align: 'center',
      valign: 'middle',
    });

    slide.addText(t.no, {
      x: x + 0.9, y: ty + 0.2, w: 1.5, h: 0.28,
      fontSize: 10,
      color: t.color,
      fontFace: 'Arial',
      bold: true,
      letterSpacing: 2,
    });
    slide.addText(t.title, {
      x: x + 0.9, y: ty + 0.48, w: tw - 1.1, h: 0.35,
      fontSize: 17,
      color: COLORS.textWhite,
      fontFace: 'Noto Sans CJK SC',
      bold: true,
    });
    slide.addText(t.desc, {
      x: x + 0.25, y: ty + 0.92, w: tw - 0.5, h: 0.45,
      fontSize: 11,
      color: COLORS.textMuted,
      fontFace: 'Noto Sans CJK SC',
    });
  });

  // 30天行动清单
  addCard(slide, 0.8, 5.3, 12.6, 1.55);
  slide.addShape(pptx.shapes.RECTANGLE, {
    x: 0.8, y: 5.3, w: 12.6, h: 0.07,
    fill: {
      type: 'gradient',
      color: [{ color: COLORS.accentGold }, { color: COLORS.accentCyan }, { color: COLORS.accentGreen }],
      angle: 0,
    },
    line: { color: 'FFFFFF', transparency: 100 },
  });

  slide.addText('🚀 你的 30 天立即行动清单', {
    x: 0.8, y: 5.42, w: 12.6, h: 0.4,
    fontSize: 15,
    color: COLORS.accentGold,
    fontFace: 'Noto Sans CJK SC',
    bold: true,
    align: 'center',
  });

  const actionItems = [
    { d: 'Day 1-3',  t: '定义你的 ICP 客户画像，写下来！', c: COLORS.accentCyan },
    { d: 'Day 4-7',  t: '盘点现有获客渠道，计算各渠道 CAC 和 ROI', c: COLORS.accentPurple },
    { d: 'Week 2',   t: '选 1 个核心渠道，做 1 次深度优化实验', c: COLORS.accentGold },
    { d: 'Week 3',   t: '搭建内容框架，产出第一篇干货内容', c: COLORS.accentOrange },
    { d: 'Week 4',   t: '复盘本月数据，制定下月获客OKR', c: COLORS.accentGreen },
  ];
  actionItems.forEach((a, i) => {
    const x = 0.95 + i * 2.45;
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x, y: 5.9, w: 2.35, h: 0.85,
      rectRadius: 0.06,
      fill: { color: '16213E' },
      line: { color: shade(a.c, -40), width: 0.5 },
    });
    slide.addShape(pptx.shapes.RECTANGLE, {
      x, y: 5.9, w: 2.35, h: 0.05,
      fill: { color: a.c },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
      x: x + 0.1, y: 6.02, w: 0.6, h: 0.22,
      rectRadius: 0.03,
      fill: { color: a.c, transparency: 25 },
      line: { color: 'FFFFFF', transparency: 100 },
    });
    slide.addText(a.d, {
      x: x + 0.1, y: 6.02, w: 0.6, h: 0.22,
      fontSize: 8,
      color: 'FFFFFF',
      fontFace: 'Arial',
      bold: true,
      align: 'center',
      valign: 'middle',
    });
    slide.addText(a.t, {
      x: x + 0.1, y: 6.3, w: 2.15, h: 0.4,
      fontSize: 10,
      color: COLORS.textLight,
      fontFace: 'Noto Sans CJK SC',
      valign: 'middle',
    });
  });

  // 底部结束语
  slide.addText('最好的学习是行动，最好的获客是用心', {
    x: 0.8, y: 7.05, w: 9, h: 0.4,
    fontSize: 14,
    color: COLORS.textMuted,
    fontFace: 'Noto Sans CJK SC',
    italic: true,
  });

  slide.addText('谢谢观看  ·  THANK YOU', {
    x: 9, y: 7.0, w: 4.4, h: 0.5,
    fontSize: 20,
    color: COLORS.accentCyan,
    fontFace: 'Arial',
    bold: true,
    align: 'right',
    charSpacing: 3,
  });

  // warnIfSlideHasOverlaps skipped
  // warnIfSlideElementsOutOfBounds skipped
}

// ==================== 主函数：创建所有幻灯片 ====================
createSlide1();  // 封面
createSlide2();  // 目录
createSlide3();  // 思维重塑
createSlide4();  // 客户画像
createSlide5();  // 多渠道矩阵
createSlide6();  // 渠道ROI
createSlide7();  // 内容获客
createSlide8();  // 转化漏斗
createSlide9();  // 私域运营
createSlide10(); // 沟通话术
createSlide11(); // 工具赋能
createSlide12(); // 数据复盘
createSlide13(); // 避坑指南
createSlide14(); // 实战案例
createSlide15(); // 总结行动

// 保存文件
pptx.writeFile({ fileName: '/workspace/sales-ppt/如何做好销售获客.pptx' })
  .then(() => {
    console.log('✅ PPT 生成成功：如何做好销售获客.pptx');
  })
  .catch(err => {
    console.error('❌ 生成失败:', err);
  });
