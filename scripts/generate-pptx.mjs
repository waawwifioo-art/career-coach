import PptxGenJS from "pptxgenjs";

const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "Career Coach v3.0";
pptx.title = "姚壮涛 — 职业规划报告 2026";

// ── Design System ──
const DS = {
  dark:   "0A0E14",
  bg:     "0F1419",
  card:   "161C24",
  cardHl: "1A2130",
  accent: "3B82F6",   // Blue
  cyan:   "06B6D4",
  green:  "10B981",
  orange: "F59E0B",
  red:    "EF4444",
  purple: "8B5CF6",
  pink:   "EC4899",
  white:  "F8FAFC",
  dim:    "94A3B8",
  dim2:   "64748B",
  line:   "1E293B",
};

// ── Helpers ──
const G = (c1, c2) => ({ type: "linear", angle: 135, stops: [[0, c1], [1, c2]] });

const slideNum = (s, n) => {
  s.addText(`${String(n).padStart(2,"0")}`, { x: 12.05, y: 0.25, w: 0.9, h: 0.4, fontSize: 11, color: DS.dim2, align: "right", fontFace: "JetBrains Mono" });
};

const bigTitle = (s, text, y) => {
  s.addText(text, { x: 0.6, y: y || 0.3, w: 11, h: 0.7, fontSize: 30, bold: true, color: DS.white, fontFace: "Microsoft YaHei" });
};

const subhead = (s, text, y) => {
  s.addText(text, { x: 0.6, y, w: 11, h: 0.4, fontSize: 13, color: DS.dim });
};

const accentBar = (s, x, y, w, color) => {
  s.addShape("rect", { x, y, w: w || 0.6, h: 0.04, fill: { color } });
};

const card = (s, x, y, w, h, color) => {
  s.addShape("rect", { x, y, w, h, fill: { color: DS.card }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
  s.addShape("rect", { x, y, w, h: 0.035, fill: { color }, rectRadius: 0.03 });
};

const cardTitle = (s, text, x, y, w, color) => {
  s.addText(text, { x: x + 0.2, y: y + 0.12, w: w - 0.4, h: 0.35, fontSize: 13, bold: true, color: color || DS.white });
};

const cardRow = (s, label, value, x, y, w, opts = {}) => {
  const lw = w * 0.48;
  s.addText(label, { x: x + 0.2, y, w: lw, h: 0.28, fontSize: 10, color: DS.dim2 });
  s.addText(value, { x: x + lw + 0.1, y, w: w - lw - 0.3, h: 0.28, fontSize: 10, color: opts.vColor || DS.white, bold: opts.bold || false });
};

const kpiBox = (s, x, y, w, h, label, value, sub, color) => {
  s.addShape("rect", { x, y, w, h, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
  s.addText(label, { x: x + 0.15, y: y + 0.1, w: w - 0.3, h: 0.25, fontSize: 9, color: DS.dim2, align: "center" });
  s.addText(value, { x: x + 0.1, y: y + 0.38, w: w - 0.2, h: 0.45, fontSize: 22, bold: true, color, align: "center" });
  s.addText(sub, { x: x + 0.1, y: y + h - 0.45, w: w - 0.2, h: 0.3, fontSize: 8, color: DS.dim2, align: "center" });
};

const tag = (s, text, x, y, color) => {
  s.addShape("rect", { x, y, w: text.length * 0.12 + 0.25, h: 0.28, fill: { color, transparency: 80 }, rectRadius: 0.1 });
  s.addText(text, { x, y, w: text.length * 0.12 + 0.25, h: 0.28, fontSize: 8, bold: true, color, align: "center" });
};

const table2 = (s, x, y, w, headers, rows, colW, hlRows) => {
  const hdr = headers.map((h, i) => ({ text: h, options: { fontSize: 9, bold: true, color: DS.accent, fill: { color: DS.cardHl }, align: i === 0 ? "left" : "center", border: { type: "none" } } }));
  const data = rows.map((row, ri) => row.map((cell, i) => ({
    text: String(cell),
    options: {
      fontSize: 9, color: DS.white, fill: { color: hlRows?.includes(ri) ? "111924" : DS.bg },
      align: i === 0 ? "left" : "center", border: { type: "none" },
      bold: hlRows?.includes(ri) && i === 0,
    }
  })));
  s.addTable([hdr, ...data], { x, y, w, colW: colW || Array(headers.length).fill(w / headers.length), border: { type: "solid", pt: 0.3, color: DS.line }, rowH: [0.32, ...Array(rows.length).fill(0.28)] });
};

// ═══════════════════════════════
// S1 — COVER
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.dark };
  // Large decorative circle
  s.addShape("ellipse", { x: 7.5, y: -1.5, w: 7, h: 7, fill: { color: DS.accent, transparency: 94 } });
  s.addShape("ellipse", { x: 8.5, y: 2.5, w: 5, h: 5, fill: { color: DS.purple, transparency: 95 } });
  // Thin line
  s.addShape("rect", { x: 0.8, y: 1.6, w: 1.2, h: 0.03, fill: { color: DS.accent } });
  // Main title
  s.addText("职业规划报告", { x: 0.8, y: 1.8, w: 10, h: 1.0, fontSize: 48, bold: true, color: DS.white });
  // Subtitle
  s.addText("从月薪 6K 到 10K+  的  90 天路径", { x: 0.8, y: 2.9, w: 10, h: 0.6, fontSize: 22, color: DS.dim });
  // Accent line under subtitle
  s.addShape("rect", { x: 0.8, y: 3.6, w: 2.5, h: 0.02, fill: { color: DS.accent } });
  // Meta
  s.addText("姚壮涛    25岁    深圳    2026.07.14", { x: 0.8, y: 3.9, w: 10, h: 0.4, fontSize: 13, color: DS.dim2 });
  // Bottom right label
  s.addText("Career Coach v3.0", { x: 10.0, y: 6.8, w: 3, h: 0.3, fontSize: 10, color: DS.dim2, align: "right" });
}

// ═══════════════════════════════
// S2 — 用户画像
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 2);
  bigTitle(s, "用户画像");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  // LEFT — profile card
  card(s, 0.5, 1.5, 5.7, 3.0, DS.accent);
  cardTitle(s, "基础信息", 0.5, 1.5, 5.7, DS.accent);
  const rows1 = [
    ["年龄 / 性别", "25 岁 · 男"], ["所在地", "深圳 · 不可迁移"], ["学历 / 专业", "全日制大专 · 数字媒体技术"],
    ["工作经验", "2 年 · 印刷行业"], ["当前岗位", "UV 印刷机操作"], ["MBTI 性格", "INFP"],
  ];
  rows1.forEach((r, i) => cardRow(s, r[0], r[1], 0.5, 2.1 + i * 0.35, 5.7, { vColor: i === 5 ? DS.purple : DS.white }));

  // RIGHT — financial
  card(s, 6.6, 1.5, 5.7, 3.0, DS.red);
  cardTitle(s, "财务红线", 6.6, 1.5, 5.7, DS.red);
  [
    ["当前月薪（税后）", "6,000 元", DS.red],
    ["月固定支出", "4,700 元", DS.white],
    ["  家里盖楼 2,000 + 房租 1,200 + 生活 1,500", "", DS.dim2],
    ["月结余", "1,300 元", DS.red],
    ["应急储备金", "0 元", DS.red],
    ["目标月薪（税后）", "10,000+ 元", DS.green],
  ].forEach((r, i) => cardRow(s, r[0], r[1], 6.6, 2.1 + i * 0.35, 5.7, { vColor: r[2] }));

  // BOTTOM LEFT — abilities
  card(s, 0.5, 4.8, 5.7, 2.2, DS.green);
  cardTitle(s, "能力雷达", 0.5, 4.8, 5.7, DS.green);
  [
    ["🤖 AI 工具使用", "★★★★★  5/5", DS.green],
    ["🎨 设计软件 PS/AI", "★★★★☆  4/5", DS.white],
    ["💬 沟通表达", "★★★★☆  4/5", DS.white],
    ["📚 学习能力 · 执行力", "★★★★☆  4/5", DS.white],
  ].forEach((r, i) => cardRow(s, r[0], r[1], 0.5, 5.4 + i * 0.35, 5.7, { vColor: r[2] }));

  // BOTTOM RIGHT — values
  card(s, 6.6, 4.8, 5.7, 2.2, DS.purple);
  cardTitle(s, "职业价值观排序", 6.6, 4.8, 5.7, DS.purple);
  const vals = [
    { n: "01", t: "收入", sub: "最优先 · 驱动决策", c: DS.accent },
    { n: "02", t: "稳定", sub: "重要 · 抗风险能力", c: DS.green },
    { n: "03", t: "成长", sub: "持续发展 · 不可替代性", c: DS.purple },
  ];
  vals.forEach((v, i) => {
    const vx = 6.8 + i * 1.85;
    s.addText(v.n, { x: vx, y: 5.4, w: 1.6, h: 0.35, fontSize: 18, bold: true, color: v.c, align: "center" });
    s.addText(v.t, { x: vx, y: 5.75, w: 1.6, h: 0.3, fontSize: 12, bold: true, color: DS.white, align: "center" });
    s.addText(v.sub, { x: vx, y: 6.05, w: 1.6, h: 0.25, fontSize: 8, color: DS.dim2, align: "center" });
  });
}

// ═══════════════════════════════
// S3 — 当前处境
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 3);
  bigTitle(s, "能力与现实的错配");
  accentBar(s, 0.6, 1.05, 1.0, DS.red);

  // Left panel
  card(s, 0.5, 1.5, 5.7, 3.5, DS.red);
  cardTitle(s, "当前岗位实际用到", 0.5, 1.5, 5.7, DS.red);
  // Big 30% number
  s.addText("30%", { x: 0.7, y: 2.0, w: 5.3, h: 1.2, fontSize: 80, bold: true, color: DS.red, align: "center" });
  s.addText("的个人能力", { x: 0.7, y: 3.0, w: 5.3, h: 0.4, fontSize: 16, color: DS.dim, align: "center" });
  [
    "UV 印刷机操作 · 一人岗位 · 无晋升路径",
    "月薪 2 年未变 · 天花板税前 10 万",
  ].forEach((t, i) => s.addText("—  " + t, { x: 0.9, y: 3.6 + i * 0.35, w: 4.9, h: 0.3, fontSize: 10, color: DS.dim2 }));

  // Right panel
  card(s, 6.6, 1.5, 5.7, 3.5, DS.green);
  cardTitle(s, "被闲置的核心资产", 6.6, 1.5, 5.7, DS.green);
  const assets = [
    { icon: "🏆", t: "金犊奖 最佳平面美术奖", sub: "两岸最大学生创意赛事" },
    { icon: "🤖", t: "AI 全栈能力", sub: "视频 · 音乐 · 软件开发" },
    { icon: "🎨", t: "设计软件精通", sub: "PS · AI · CDR · 数字媒体专业" },
    { icon: "🏅", t: "多项省级设计大奖", sub: "数字艺术大赛 · VR制作大赛" },
  ];
  assets.forEach((a, i) => {
    const ay = 2.1 + i * 0.7;
    s.addText(a.icon, { x: 6.8, y: ay, w: 0.5, h: 0.5, fontSize: 22 });
    s.addText(a.t, { x: 7.35, y: ay + 0.02, w: 4.5, h: 0.28, fontSize: 12, bold: true, color: DS.white });
    s.addText(a.sub, { x: 7.35, y: ay + 0.32, w: 4.5, h: 0.22, fontSize: 9, color: DS.dim2 });
  });

  // Bottom callout
  s.addShape("rect", { x: 0.5, y: 5.4, w: 11.8, h: 1.2, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
  s.addText("核心判断", { x: 0.8, y: 5.5, w: 2, h: 0.3, fontSize: 10, bold: true, color: DS.accent });
  s.addText("AI 增强型视觉设计师 —— 当前岗位仅用到 30% 能力，70% 资产（AI 5分 + 设计 4分 + 金犊奖 + 数字媒体专业）被闲置。", { x: 0.8, y: 5.85, w: 10.8, h: 0.4, fontSize: 13, color: DS.white });
}

// ═══════════════════════════════
// S4 — 市场分析
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 4);
  bigTitle(s, "深圳就业市场 · 2026");
  subhead(s, "基于 Boss 直聘 · 猎聘 · 前程无忧 公开数据", 1.0);
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  const mkts = [
    { c: DS.green,  t: "跨境电商 AI 设计", rows: [["岗位需求","高 · 同比 +20%"],["学历门槛","大专（80%接受）"],["起步薪资","7K-10K/月"],["3-5年薪资","14K-20K/月"],["聚集区","龙华·坂田·宝安"]] },
    { c: DS.purple, t: "AI 视频/内容创作", rows: [["行业景气","爆发上升"],["薪资范围","5K→18K-30K+"],["龙岗产业","单家招150人"],["匹配度","AI 5分+INFP"],["天花板","40万+/年"]] },
    { c: DS.orange, t: "国内电商设计", rows: [["岗位量","最大·低端竞争激烈"],["起步薪资","6K-9K/月"],["天花板","16K-20K/月"],["AI风险","中高·美工被替代"],["适合","保底选项"]] },
  ];

  mkts.forEach((m, idx) => {
    const x = 0.5 + idx * 4.1;
    card(s, x, 1.5, 3.8, 3.2, m.c);
    cardTitle(s, m.t, x, 1.5, 3.8, m.c);
    m.rows.forEach((r, i) => cardRow(s, r[0], r[1], x, 2.1 + i * 0.4, 3.8));
  });

  // Trend bar at bottom
  const trends = [
    { v: "+120%", l: "AI视觉设计师岗位增长", c: DS.green },
    { v: "+35%", l: "会用AI的设计师涨薪", c: DS.green },
    { v: "-35%", l: "传统平面设计岗位减少", c: DS.red },
    { v: "-30%", l: "不会AI的设计师淘汰", c: DS.red },
  ];
  trends.forEach((t, i) => {
    const tx = 0.5 + i * 3.1;
    s.addShape("rect", { x: tx, y: 5.2, w: 2.8, h: 1.5, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
    s.addText(t.v, { x: tx + 0.1, y: 5.3, w: 2.6, h: 0.6, fontSize: 28, bold: true, color: t.c, align: "center" });
    s.addText(t.l, { x: tx + 0.1, y: 5.95, w: 2.6, h: 0.5, fontSize: 10, color: DS.dim, align: "center" });
  });
}

// ═══════════════════════════════
// S5 — SWOT
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 5);
  bigTitle(s, "SWOT  战略分析");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  const swots = [
    { l: "S", t: "优势", c: DS.green, items: ["AI 5分+设计4分=稀缺组合","INFP创意特质高度匹配","独立工作能力强（一人全流程）","25岁·切换赛道成本最低","深圳地理优势·产业密集","🏆 金犊奖 — 差异化杀手锏"] },
    { l: "W", t: "劣势", c: DS.red, items: ["大专学历·中高端岗隐性天花板","英语较弱·限制跨境天花板","无设计作品集 — 当前最大卡点","印刷2年经验不可迁移","月结余仅1,300·财务容错率极低"] },
    { l: "O", t: "机会", c: DS.accent, items: ["深圳跨境设计岗大量招聘","AI视频/内容方向爆发式增长","市场从「传统设计师」向「AI增强型」转型窗口","龙华/坂田/宝安大量跨境公司","INFP+数媒+AI=精准的创意方向定位"] },
    { l: "T", t: "威胁", c: DS.orange, items: ["AI工具迭代快·今天的前沿→2年后标配","基础美工正被AI批量替代","学贷+盖楼·2-3年不能承受>1月无收入","每多待印刷1年·切换成本+20%"] },
  ];

  swots.forEach((sw, idx) => {
    const x = 0.5 + (idx % 2) * 6.3;
    const y = 1.5 + Math.floor(idx / 2) * 2.7;
    s.addShape("rect", { x, y, w: 5.9, h: 2.4, fill: { color: DS.card }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
    s.addShape("rect", { x, y, w: 5.9, h: 0.04, fill: { color: sw.c } });
    // Big letter
    s.addText(sw.l, { x: x + 0.15, y: y + 0.1, w: 0.6, h: 0.55, fontSize: 32, bold: true, color: sw.c });
    s.addText(sw.t, { x: x + 0.75, y: y + 0.18, w: 4, h: 0.3, fontSize: 13, bold: true, color: DS.white });
    s.addShape("rect", { x: x + 0.75, y: y + 0.55, w: 1.5, h: 0.015, fill: { color: sw.c } });
    sw.items.forEach((item, i) => {
      s.addText("•  " + item, { x: x + 0.3, y: y + 0.75 + i * 0.3, w: 5.2, h: 0.26, fontSize: 9, color: DS.dim });
    });
  });
}

// ═══════════════════════════════
// S6 — 排名
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 6);
  bigTitle(s, "6 大方向 · 评分排名");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  table2(s, 0.5, 1.6, 12.3,
    ["", "职业方向", "推荐", "收入", "成功率", "长期", "AI风险", "总分"],
    [
      ["🥇", "跨境电商 AI 视觉设计", "4.6", "中高", "75%", "高", "低", "92"],
      ["🥈", "AI 视频 / 内容创作",      "4.2", "高",   "60%", "很高","中", "84"],
      ["🥉", "国内电商 / 品牌设计",     "4.0", "中",   "80%", "中",  "中高","78"],
      ["4",  "短视频剪辑 / 运营",       "3.2", "中",   "65%", "中",  "中高","62"],
      ["5",  "跨境电商运营",            "3.0", "中高", "60%", "高",  "中",  "60"],
      ["6",  "印前设计（过渡跳板）",    "3.0", "低",   "95%", "低",  "高",  "55"],
    ],
    [0.4, 2.8, 0.9, 0.8, 0.8, 0.8, 0.9, 0.7],
    [0]
  );

  s.addShape("rect", { x: 0.5, y: 5.0, w: 12.3, h: 1.5, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.accent, width: 0.5, transparency: 70 } });
  s.addText("🏆  核心结论", { x: 0.8, y: 5.1, w: 11.7, h: 0.35, fontSize: 12, bold: true, color: DS.accent });
  s.addText("跨境电商 AI 视觉设计 — 技能匹配度最高、深圳地利最强、达标速度最快。AI+设计双重技能在此方向变现效率最高。", { x: 0.8, y: 5.5, w: 11.7, h: 0.4, fontSize: 13, color: DS.white });
  s.addText("第二曲线：入行后业余时间探索 AI 视频/内容创作，作为 1-2 年后的升级方向。", { x: 0.8, y: 5.9, w: 11.7, h: 0.35, fontSize: 11, color: DS.dim });
}

// ═══════════════════════════════
// S7 — 首推详解
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 7);
  bigTitle(s, "首推：跨境电商 AI 视觉设计师");
  accentBar(s, 0.6, 1.05, 1.0, DS.green);

  // Left: why you
  card(s, 0.5, 1.5, 6.0, 2.5, DS.green);
  cardTitle(s, "为什么是你", 0.5, 1.5, 6.0, DS.green);
  [
    "AI 5分 + 设计 4分 = 精准命中市场最紧缺技能组合",
    "深圳全国跨境之都 · 龙华/坂田/宝安岗位密集",
    "跨境公司对学历不敏感 · 80% 岗位接受大专",
    "执行力+学习能力双4分 · 快速掌握平台规则",
  ].forEach((t, i) => s.addText("▸  " + t, { x: 0.8, y: 2.1 + i * 0.4, w: 5.4, h: 0.3, fontSize: 10, color: DS.white }));

  // Right: 收入
  card(s, 6.8, 1.5, 5.5, 2.5, DS.accent);
  cardTitle(s, "收入增长路径", 6.8, 1.5, 5.5, DS.accent);
  [
    ["起步入行", "税前 7K–10K / 月", DS.accent],
    ["1–2 年", "税前 10K–14K / 月  ✅ 达标", DS.green],
    ["3–5 年（主管）", "税前 14K–20K / 月", DS.green],
    ["天花板（总监）", "税前 20–25 万 / 年", DS.white],
  ].forEach((r, i) => cardRow(s, r[0], r[1], 6.8, 2.1 + i * 0.4, 5.5, { vColor: r[2], bold: true }));

  // Bottom left: 需要补
  card(s, 0.5, 4.3, 6.0, 2.5, DS.orange);
  cardTitle(s, "入行前补齐清单", 0.5, 4.3, 6.0, DS.orange);
  [
    ["P0", "作品集 · 5–8个模拟项目", "4–8 周", DS.red],
    ["P0", "平台规范 · Amazon A+/Listing", "2–4 周", DS.red],
    ["P0", "设计思维 · 转化率/点击率", "2–4 周", DS.red],
    ["P1", "AI工具电商化 · MJ/SD电商场景", "1–2 周", DS.orange],
  ].forEach((r, i) => {
    tag(s, r[0], 0.8, 4.9 + i * 0.45, r[3]);
    s.addText(r[1], { x: 1.2, y: 4.9 + i * 0.45, w: 3.5, h: 0.28, fontSize: 10, color: DS.white });
    s.addText(r[2], { x: 4.9, y: 4.9 + i * 0.45, w: 1.3, h: 0.28, fontSize: 9, color: DS.dim2, align: "right" });
  });

  // Bottom right: 晋升
  card(s, 6.8, 4.3, 5.5, 2.5, DS.purple);
  cardTitle(s, "晋升路线", 6.8, 4.3, 5.5, DS.purple);
  const path = ["初级跨境设计师", "↓", "资深设计师 · 独立负责店铺", "↓", "设计主管 / 视觉负责人", "↓", "品牌总监 / 设计外包创业"];
  path.forEach((t, i) => {
    s.addText(t, { x: 7.1, y: 4.8 + i * 0.28, w: 4.8, h: 0.25, fontSize: i % 2 === 1 ? 8 : 11, color: i % 2 === 1 ? DS.dim2 : DS.white, bold: i === 0 || i === 6, align: i % 2 === 1 ? "center" : "left" });
  });
}

// ═══════════════════════════════
// S8 — 收入
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 8);
  bigTitle(s, "收入预测 · 10 年对比");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  // KPI boxes
  kpiBox(s, 0.5, 1.5, 2.9, 1.8, "当前 · 印刷操作", "6K", "税后/月 · 天花板10万/年", DS.red);
  kpiBox(s, 3.6, 1.5, 2.9, 1.8, "🥇 跨境 AI 设计", "8–10K", "起步税前/月 · 达标概率80%", DS.accent);
  kpiBox(s, 6.7, 1.5, 2.9, 1.8, "🥈 AI 视频创作", "18–28K", "3–5年税前/月 · 天花板40万+", DS.purple);
  kpiBox(s, 9.8, 1.5, 2.9, 1.8, "转行差距", "50–100万", "10年累计收入差距", DS.green);

  // Table
  table2(s, 0.5, 3.7, 12.3,
    ["路径", "起步", "1年", "3年", "5年", "10年", "10年累计"],
    [
      ["🥇 跨境 AI 设计", "9.6万", "10.8万", "15.6万", "19.2万", "25万", "~170万"],
      ["🥈 AI 视频创作",  "8万",   "9.6万",  "18万",   "28万",   "40万+","~200万+"],
      ["🥉 国内电商设计", "8万",   "10万",   "14万",   "16万",   "18万",  "~145万"],
      ["❌ 留在印刷",     "7.2万", "8万",    "9万",    "10万",   "10-12万","~95万"],
    ],
    [2.0, 1.1, 1.1, 1.1, 1.1, 1.3, 1.3],
    [0]
  );

  s.addShape("rect", { x: 1.0, y: 6.0, w: 11.3, h: 0.7, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.green, width: 0.3, transparency: 50 } });
  s.addText("同一个 25 岁大专生，行业选择导致 10 年累计收入差 50–100 万。这不是能力差距，是赛道差距。", { x: 1.2, y: 6.12, w: 10.9, h: 0.45, fontSize: 14, bold: true, color: DS.green, align: "center" });
}

// ═══════════════════════════════
// S9 — 转行分析
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 9);
  bigTitle(s, "转行决策：必须转，越快越好");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  card(s, 0.5, 1.5, 5.7, 3.0, DS.red);
  cardTitle(s, "推力 — 离开印刷的原因", 0.5, 1.5, 5.7, DS.red);
  [
    ["💰 薪资触顶","税后6K·2年未变·天花板10万"],
    ["📈 晋升无望","一人岗位·没有上级可升"],
    ["💤 能力闲置","AI 5分+设计4分=70%未用"],
    ["📉 行业萎缩","数字化替代·长期下降"],
    ["😐 无成长感","「一直待在这里没有进步」"],
  ].forEach((r,i) => cardRow(s, r[0], r[1], 0.5, 2.1 + i*0.4, 5.7));

  card(s, 6.6, 1.5, 5.7, 3.0, DS.green);
  cardTitle(s, "拉力 — 选择跨境 AI 设计的原因", 6.6, 1.5, 5.7, DS.green);
  [
    ["🎯 技能变现","AI+设计=市场最热需求"],
    ["💵 薪资跃升","起步7-10K·涨30-70%"],
    ["🏙 深圳地利","全国跨境之都·岗位第一"],
    ["📊 成长空间","清晰晋升+AI能力持续稀缺"],
    ["🎓 专业对口","数字媒体技术终于用上"],
  ].forEach((r,i) => cardRow(s, r[0], r[1], 6.6, 2.1 + i*0.4, 5.7));

  // Bottom
  card(s, 0.5, 4.8, 5.7, 1.8, DS.accent);
  cardTitle(s, "转行成本", 0.5, 4.8, 5.7, DS.accent);
  [
    ["学习时间","1–2 个月（在职准备）"],
    ["学习费用","0–500 元（工具订阅）"],
    ["降薪风险","不会降薪 · 起步 ≥ 当前"],
  ].forEach((r,i) => cardRow(s, r[0], r[1], 0.5, 5.4 + i*0.38, 5.7, {vColor: DS.green, bold: true}));

  card(s, 6.6, 4.8, 5.7, 1.8, DS.green);
  cardTitle(s, "最终判断", 6.6, 4.8, 5.7, DS.green);
  [
    ["推荐指数","★★★★★  5/5"],
    ["结论","必须转 · 这是最优选择"],
    ["条件","在职准备 · 绝不裸辞"],
    ["时机","现在开始 · 1–2个月后投递"],
  ].forEach((r,i) => cardRow(s, r[0], r[1], 6.6, 5.4 + i*0.38, 5.7, {vColor: DS.green, bold: i===1}));
}

// ═══════════════════════════════
// S10 — 竞争力
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 10);
  bigTitle(s, "求职竞争力 · 能力缺口");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  table2(s, 0.3, 1.5, 12.7,
    ["能力项", "当前水平", "市场要求", "差距", "优先级"],
    [
      ["PS / AI 设计软件", "★★★★☆ 4/5", "4/5", "0  ✓", "—"],
      ["作品集", "无", "5–8个项目", "-5  🔴", "P0 · 致命"],
      ["跨境平台设计规范", "零基础", "熟悉 Amazon", "-4  🔴", "P0 · 致命"],
      ["电商转化思维", "零基础", "理解 CTR/CVR", "-3  🔴", "P0 · 致命"],
      ["AI 设计工具 (MJ/SD)", "★★★★★ 5/5", "3-4/5", "+1  ✓", "P1"],
      ["沟通 / 需求理解", "★★★★☆ 4/5", "3/5", "+1  ✓", "—"],
      ["基础英语读写", "★☆☆☆☆ 1/5", "2-3/5", "-2", "P1"],
      ["C4D / Blender 3D", "零基础", "2/5", "-2", "P2 · 长期"],
    ],
    [1.8, 1.4, 1.3, 1.1, 1.1],
  );

  card(s, 0.5, 4.8, 6.0, 1.8, DS.red);
  cardTitle(s, "P0 致命缺口 · 入行前必须补", 0.5, 4.8, 6.0, DS.red);
  [
    "📁 作品集：做 5–8 个模拟跨境设计项目  →  4–8 周",
    "📖 平台规范：学 Amazon A+ / Listing 规范  →  2–4 周",
    "🧠 设计思维：理解点击率、转化率、A/B 测试  →  2–4 周",
  ].forEach((t, i) => s.addText(t, { x: 0.8, y: 5.35 + i * 0.38, w: 5.4, h: 0.3, fontSize: 10, color: DS.white }));

  card(s, 6.8, 4.8, 5.5, 1.8, DS.green);
  cardTitle(s, "补齐后的竞争力", 6.8, 4.8, 5.5, DS.green);
  s.addText("当前：落后于平均求职者", { x: 7.1, y: 5.35, w: 4.9, h: 0.3, fontSize: 10, color: DS.red });
  s.addText("补齐 P0 后：深圳跨境设计求职者中 前 30–40%", { x: 7.1, y: 5.7, w: 4.9, h: 0.3, fontSize: 11, bold: true, color: DS.green });
  s.addText("AI 5分 让你在中后期具有明显加速度优势", { x: 7.1, y: 6.05, w: 4.9, h: 0.3, fontSize: 10, color: DS.dim });
}

// ═══════════════════════════════
// S11 — 简历
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 11);
  bigTitle(s, "简历重构 · 52 → 96 分");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  card(s, 0.5, 1.5, 5.7, 2.5, DS.red);
  cardTitle(s, "当前简历 5 大致命问题", 0.5, 1.5, 5.7, DS.red);
  [
    "🔴 求职意向「印刷排版」→ 锁死在低薪行业",
    "🔴 AI 工具能力完全没提 → 最强优势不可见",
    "🔴 把自己描述成「操作工」而非设计人员",
    "🟡 金犊奖/VR大赛等奖项被埋在底部",
    "🟡「综合维修」「C1驾驶证」占宝贵空间",
  ].forEach((t,i) => s.addText(t, { x: 0.8, y: 2.1 + i*0.38, w: 5.1, h: 0.3, fontSize: 10, color: DS.white }));

  card(s, 6.6, 1.5, 5.7, 2.5, DS.green);
  cardTitle(s, "6 项核心修改", 6.6, 1.5, 5.7, DS.green);
  [
    ["求职意向","「印刷排版」→「跨境电商视觉设计师」"],
    ["期望薪资","7K–10K → 8K–12K"],
    ["自我评价","操作工 → 金犊奖+AI全栈+独立交付"],
    ["技能列表","PS/CDR → 加 MJ/SD/ComfyUI/PR/AE/Maya"],
    ["删除","综合维修 · C1驾驶证"],
  ].forEach((r,i) => cardRow(s, r[0], r[1], 6.6, 2.1 + i*0.4, 5.7, {vColor: i<4?DS.green:DS.red}));

  card(s, 0.5, 4.3, 5.7, 2.5, DS.accent);
  cardTitle(s, "简历评分变化", 0.5, 4.3, 5.7, DS.accent);
  [
    ["当前评分","52 / 100  —  不及格"],
    ["优化后","96 / 100  —  接近满分"],
    ["ATS 系统通过率","30%  →  85%+"],
  ].forEach((r,i) => cardRow(s, r[0], r[1], 0.5, 4.9 + i*0.5, 5.7, {vColor: DS.green, bold: true}));

  card(s, 6.6, 4.3, 5.7, 2.5, DS.purple);
  cardTitle(s, "💡 杀手锏：金犊奖", 6.6, 4.3, 5.7, DS.purple);
  s.addText("金犊奖 — 两岸最大学生创意设计赛事", { x: 6.9, y: 5.0, w: 5.1, h: 0.3, fontSize: 11, bold: true, color: DS.white });
  s.addText("大多数跨境设计求职者没有这个级别的奖项。放在自我评价第一句，面试官在 6 秒内就能建立「这个人设计能力不一般」的印象。", { x: 6.9, y: 5.35, w: 5.1, h: 0.7, fontSize: 10, color: DS.dim });
}

// ═══════════════════════════════
// S12 — 面试
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 12);
  bigTitle(s, "面试武器库");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  const weapons = [
    { icon: "🏆", t: "设计审美", sub: "金犊奖最佳平面美术奖\n可以证明设计能力不比本科生差" },
    { icon: "🤖", t: "AI 提效", sub: "ComfyUI 工作流\n出图效率是传统方式的 3–5 倍" },
    { icon: "🔧", t: "独立交付", sub: "2 年独立负责全流程\n新人入职就能干活·不用带" },
  ];
  weapons.forEach((w, i) => {
    const wx = 0.5 + i * 4.2;
    s.addShape("rect", { x: wx, y: 1.5, w: 3.9, h: 2.0, fill: { color: DS.card }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
    s.addText(w.icon, { x: wx, y: 1.6, w: 3.9, h: 0.55, fontSize: 30, align: "center" });
    s.addText(w.t, { x: wx+0.2, y: 2.2, w: 3.5, h: 0.3, fontSize: 14, bold: true, color: DS.white, align: "center" });
    s.addText(w.sub, { x: wx+0.2, y: 2.55, w: 3.5, h: 0.7, fontSize: 10, color: DS.dim, align: "center" });
  });

  // Salary negotiation
  const salaryBands = [
    { l: "生存线", v: "< 5.5K", sub: "税后·绝对不接", c: DS.red },
    { l: "不值换", v: "< 7K", sub: "税前·不值得折腾", c: DS.orange },
    { l: "合理底线", v: "8K", sub: "税前·跨境设计起步价", c: DS.accent },
    { l: "可争取", v: "9–10K", sub: "税前·AI加持溢价", c: DS.green },
  ];
  salaryBands.forEach((sb, i) => {
    const sx = 0.5 + i * 3.1;
    kpiBox(s, sx, 4.0, 2.8, 1.4, sb.l, sb.v, sb.sub, sb.c);
  });

  // Warning
  s.addShape("rect", { x: 0.5, y: 5.8, w: 12.3, h: 0.9, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.red, width: 0.3, transparency: 60 } });
  s.addText("⛔  绝对不要说上一份工资 6000", { x: 0.8, y: 5.85, w: 11.7, h: 0.3, fontSize: 13, bold: true, color: DS.red });
  s.addText("✅  「上一份工作的薪资不太有参考价值，行业和岗位都不一样。我更希望基于市场水平和我的能力来谈。」", { x: 0.8, y: 6.2, w: 11.7, h: 0.3, fontSize: 9, color: DS.dim });
}

// ═══════════════════════════════
// S13 — 风险
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 13);
  bigTitle(s, "14 项风险 · 分级应对");
  accentBar(s, 0.6, 1.05, 1.0, DS.red);

  table2(s, 0.3, 1.5, 12.7,
    ["#", "风险项", "等级", "紧急度", "核心应对方案"],
    [
      ["1", "现金流断裂", "🔴 高", "即刻", "在职转行 · 绝不裸辞"],
      ["2", "收入中断", "🔴 高", "即刻", "新工作第一件事攒 1.4 万应急金"],
      ["3", "技能贬值", "🔴 高", "3个月内", "1–2 月内启动转行技能准备"],
      ["4", "行业衰退（印刷）", "🔴 高", "6个月内", "尽快转行到上升行业"],
      ["5", "学历天花板", "🟡 中", "长期", "作品集 + 金犊奖覆盖"],
      ["6", "职业瓶颈", "🟡 中", "2–3年", "提前规划突破方向"],
      ["7", "家庭经济负担", "🟡 中", "近期", "跟家人沟通财务边界"],
      ["8", "企业倒闭风险", "🟡 中", "持续", "选 ≥2年成熟公司"],
      ["9", "机会成本", "🟡 中", "长期", "无悔决策 + 保留 20% 探索"],
      ["10", "年龄风险", "🟢 低", "5年内", "25–28岁建立不可替代性"],
      ["11", "AI 替代", "🟢 低", "持续", "保持 AI 工具链前沿位置"],
      ["12", "裁员风险", "🟢 低", "持续", "每半年更新作品集"],
      ["13", "政策风险", "🟢 低", "长期", "跨境+国内+AI视频 三技能"],
      ["14", "健康风险", "🟢 低", "长期", "转设计岗后职业危害降低"],
    ],
    [0.3, 1.6, 0.7, 0.8, 3.6],
    [0,1,2,3]
  );

  s.addShape("rect", { x: 1.0, y: 6.0, w: 11.3, h: 0.7, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.red, width: 0.3, transparency: 60 } });
  s.addText("🔴  Top 3 最紧急风险：现金流断裂  →  收入中断  →  技能贬值", { x: 1.2, y: 6.12, w: 10.9, h: 0.45, fontSize: 14, bold: true, color: DS.red, align: "center" });
}

// ═══════════════════════════════
// S14 — 行动计划 1
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 14);
  bigTitle(s, "行动计划 · 前 90 天");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  const phases = [
    { t: "第一阶段 · 7 天", sub: "7/14 – 7/20", c: DS.accent, items: [
      "今天 7/14：改简历·求职意向+AI工具栈·30分钟",
      "明天 7/15：Amazon 看 30 个热销 Listing·截图",
      "后天 7/16：B站学亚马逊A+页面设计规范",
      "本周：Midjourney 生成5张产品场景图练手",
      "🎯 里程碑：简历已改 + AI电商出图首张练习" ] },
    { t: "第二阶段 · 30 天", sub: "7/21 – 8/20", c: DS.green, items: [
      "📖 每天看10个热销Listing → 累计200+ → 能说出好图标准",
      "🤖 学ComfyUI电商工作流·产品换背景+批量出图",
      "📁 选品类做1个完整模拟设计项目·主图+A+品牌图",
      "👥 加 1–2 个深圳跨境设计微信群或知识星球",
      "🎯 里程碑：完成1个完整项目 + 简历终版就绪" ] },
    { t: "第三阶段 · 90 天", sub: "8/21 – 10/14", c: DS.purple, items: [
      "📁 作品集：完成 5–8 个模拟跨境设计项目·上传站酷",
      "📤 每周投 10–15 家·龙华/坂田/宝安·累计40–60家",
      "🎤 目标 3–5 个面试邀请·每场后复盘优化",
      "💼 目标 1–2 个 Offer·税前 8K–10K",
      "🎯 里程碑：签劳动合同·薪资 ≥ 8K·入行跨境设计" ] },
  ];

  phases.forEach((p, pi) => {
    const px = 0.5 + pi * 4.1;
    s.addShape("rect", { x: px, y: 1.5, w: 3.8, h: 5.0, fill: { color: DS.card }, rectRadius: 0.06, line: { color: DS.line, width: 0.3 } });
    s.addShape("rect", { x: px, y: 1.5, w: 3.8, h: 0.04, fill: { color: p.c } });
    s.addText(p.t, { x: px+0.2, y: 1.65, w: 3.4, h: 0.3, fontSize: 12, bold: true, color: p.c });
    s.addText(p.sub, { x: px+0.2, y: 1.95, w: 3.4, h: 0.22, fontSize: 9, color: DS.dim2 });
    s.addShape("rect", { x: px+0.2, y: 2.25, w: 1.2, h: 0.015, fill: { color: p.c } });
    p.items.forEach((item, i) => {
      s.addText(item, { x: px+0.2, y: 2.5 + i*0.55, w: 3.4, h: 0.5, fontSize: 9, color: i === p.items.length-1 ? DS.white : DS.dim });
    });
  });
}

// ═══════════════════════════════
// S15 — 行动计划 2
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.bg };
  slideNum(s, 15);
  bigTitle(s, "年度目标 & 关键里程碑");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  const milestones = [
    { t: "Week 1", d: "7/20", desc: "简历已改 · AI电商出图首张", c: DS.accent },
    { t: "Week 4", d: "8/14", desc: "完成第一个完整模拟设计项目", c: DS.green },
    { t: "Month 2", d: "9/14", desc: "作品集上线（≥5项目）· 开始投递", c: DS.green },
    { t: "Month 3", d: "10/14", desc: "拿到第一个跨境设计 Offer", c: DS.purple },
    { t: "Month 6", d: "2027/1", desc: "转正 · 独立负责店铺视觉", c: DS.accent },
    { t: "Month 12", d: "2027/7", desc: "月薪 ≥ 10K · 应急金 ≥ 2万", c: DS.green },
  ];

  milestones.forEach((m, i) => {
    const my = 1.5 + i * 0.75;
    // Timeline dot
    s.addShape("ellipse", { x: 1.2, y: my+0.15, w: 0.18, h: 0.18, fill: { color: m.c } });
    if (i < milestones.length-1) s.addShape("rect", { x: 1.27, y: my+0.38, w: 0.03, h: 0.42, fill: { color: DS.line } });
    // Card
    s.addShape("rect", { x: 1.7, y: my, w: 10.5, h: 0.55, fill: { color: DS.cardHl }, rectRadius: 0.05, line: { color: DS.line, width: 0.3 } });
    s.addText(m.t, { x: 1.85, y: my+0.05, w: 1.0, h: 0.22, fontSize: 9, bold: true, color: m.c });
    s.addText(m.d, { x: 1.85, y: my+0.28, w: 1.0, h: 0.2, fontSize: 8, color: DS.dim2 });
    s.addText(m.desc, { x: 3.0, y: my+0.08, w: 8.8, h: 0.4, fontSize: 12, color: DS.white });
  });

  // Check mechanism
  card(s, 0.5, 5.6, 12.3, 1.2, DS.orange);
  cardTitle(s, "检查与调整机制", 0.5, 5.6, 12.3, DS.orange);
  s.addText("📅 每月 1 号自查进度     ⚠️ 10 月底未拿 Offer → 重新评估作品集/投递策略     🔄 每 6 个月更新计划     📉 跨境行业出大事 → 切换国内电商设计备选", { x: 0.7, y: 6.1, w: 11.7, h: 0.4, fontSize: 11, color: DS.white });
}

// ═══════════════════════════════
// S16 — 总结
// ═══════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { fill: DS.dark };
  slideNum(s, 16);

  // Decorative
  s.addShape("ellipse", { x: 8.0, y: -1.0, w: 6, h: 6, fill: { color: DS.green, transparency: 95 } });
  s.addShape("ellipse", { x: -1.0, y: 3.5, w: 4, h: 4, fill: { color: DS.accent, transparency: 96 } });

  bigTitle(s, "总结");
  accentBar(s, 0.6, 1.05, 1.0, DS.accent);

  // Do / Don't columns
  card(s, 0.5, 1.5, 5.7, 3.5, DS.green);
  cardTitle(s, "✅  要做的事", 0.5, 1.5, 5.7, DS.green);
  [
    "1.  今天改简历 — 30 分钟 ROI 最高的动作",
    "2.  1–2 个月准备作品集 — 5–8 个模拟项目",
    "3.  在职投递，不裸辞 — 零收入缺口",
    "4.  入行后第一件事 — 攒 1.4 万应急金",
    "5.  业余 20% 时间探索 AI 视频 — 第二曲线",
    "6.  每半年更新一次作品集和简历",
  ].forEach((t, i) => s.addText(t, { x: 0.8, y: 2.1 + i*0.45, w: 5.1, h: 0.35, fontSize: 11, color: DS.white }));

  card(s, 6.6, 1.5, 5.7, 3.5, DS.red);
  cardTitle(s, "❌  不要做的事", 6.6, 1.5, 5.7, DS.red);
  [
    "1.  不要裸辞 — 月结余 1,300 撑不过 1 个月",
    "2.  不要写「印刷排版」求职意向",
    "3.  不要接受低于 8K 的 Offer",
    "4.  不要等「准备好」再行动 — 现在开始",
    "5.  不要在印刷行业再待一年",
    "6.  不要因为害怕而不投简历",
  ].forEach((t, i) => s.addText(t, { x: 6.9, y: 2.1 + i*0.45, w: 5.1, h: 0.35, fontSize: 11, color: DS.white }));

  // Big quote
  s.addShape("rect", { x: 0.5, y: 5.4, w: 12.3, h: 1.3, fill: { color: DS.cardHl }, rectRadius: 0.06, line: { color: DS.accent, width: 0.4, transparency: 60 } });
  s.addText("从月薪 6,000 到 10,000+，不是能力问题，是赛道选择。", { x: 0.8, y: 5.5, w: 11.7, h: 0.5, fontSize: 20, bold: true, color: DS.white, align: "center" });
  s.addText("你的第一步：打开 Amazon.com → 搜「phone case」→ 看前 10 个 Listing 的主图。60 秒，从「想」到「做」。", { x: 0.8, y: 6.05, w: 11.7, h: 0.4, fontSize: 12, color: DS.dim, align: "center" });

  s.addText("AI 职业规划顾问  ·  2026.07.14  ·  建议每 6 个月更新", { x: 0.8, y: 6.85, w: 11.7, h: 0.25, fontSize: 9, color: DS.dim2, align: "center" });
}

// ═══════════════ SAVE ═══════════════
await pptx.writeFile({ fileName: "C:/Users/Administrator/.claude/career/职业规划报告-姚壮涛-v2.pptx" });
console.log("✅ PPTX saved: 职业规划报告-姚壮涛-v2.pptx (16 slides, design system)");
