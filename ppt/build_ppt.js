const PptxGenJS = require("pptxgenjs");
const {
  autoFontSize,
  calcTextBox,
  warnIfSlideHasOverlaps,
  warnIfSlideElementsOutOfBounds,
} = require("./pptxgenjs_helpers");

const pptx = new PptxGenJS();
pptx.defineLayout({ name: "LAYOUT_WIDE", width: 13.33, height: 7.5 });
pptx.layout = "LAYOUT_WIDE";

// 主题配色
const C = {
  bg: "0B1220",
  bg2: "121B2E",
  primary: "00D4FF",
  accent: "00FF88",
  warn: "FFCC00",
  danger: "FF3366",
  purple: "A855F7",
  text: "E8EDF5",
  textMuted: "8A94A6",
  white: "FFFFFF",
  cardBg: "1A2540",
};

// 字体
const F = {
  title: "Microsoft YaHei",
  body: "Microsoft YaHei",
  mono: "Consolas",
};

// ===== 封面 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  // 顶部光带
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.06, fill: { color: C.primary } });

  // 大标题
  slide.addText("AI 动态调控红绿灯系统", {
    x: 0.8, y: 1.8, w: 11.5, h: 1.2,
    fontFace: F.title, fontSize: 44, bold: true, color: C.white,
    align: "left", lineSpacingMultiple: 1.1,
  });

  // 副标题
  slide.addText("交通信号自适应系统 · 城市网格路网协同调度", {
    x: 0.8, y: 3.1, w: 11.5, h: 0.6,
    fontFace: F.title, fontSize: 22, color: C.primary,
    align: "left",
  });

  // 赛道标签
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.8, y: 4.1, w: 3.2, h: 0.5,
    fill: { color: C.purple }, rectRadius: 0.1,
  });
  slide.addText("Genesis 创世纪跨界赛道", {
    x: 0.8, y: 4.1, w: 3.2, h: 0.5,
    fontFace: F.body, fontSize: 14, color: C.white, align: "center", valign: "middle",
  });

  // 核心亮点
  const highlights = [
    { label: "AI 视觉识别", value: "YOLO + ByteTrack 车流检测" },
    { label: "动态配时算法", value: "LSTM 预测 + 强化学习优化" },
    { label: "Web3 数据治理", value: "交通数据上链存证 + DAO 治理" },
    { label: "多路口协同", value: "2横2纵网格 · 绿波带联动" },
  ];
  highlights.forEach((h, i) => {
    const y = 5.0 + i * 0.5;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.8, y: y, w: 1.8, h: 0.4,
      fill: { color: C.cardBg }, rectRadius: 0.06,
    });
    slide.addText(h.label, {
      x: 0.8, y: y, w: 1.8, h: 0.4,
      fontFace: F.body, fontSize: 11, color: C.accent, align: "center", valign: "middle", bold: true,
    });
    slide.addText(h.value, {
      x: 2.8, y: y, w: 8, h: 0.4,
      fontFace: F.body, fontSize: 13, color: C.text, valign: "middle",
    });
  });

  // 底部
  slide.addText("2026 智慧城市创新大赛", {
    x: 0.8, y: 6.9, w: 6, h: 0.4,
    fontFace: F.body, fontSize: 12, color: C.textMuted,
  });
  slide.addText("AI × Web3 × 交通", {
    x: 7, y: 6.9, w: 5.5, h: 0.4,
    fontFace: F.body, fontSize: 12, color: C.textMuted, align: "right",
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第2页：行业痛点 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  // 标题栏
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: C.bg2 } });
  slide.addText("行业痛点与市场机遇", {
    x: 0.6, y: 0.2, w: 8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.white, valign: "middle",
  });
  slide.addText("01", {
    x: 12.0, y: 0.2, w: 0.8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.primary, align: "right", valign: "middle",
  });

  // 四个痛点卡片
  const pains = [
    { icon: "🚗", title: "交通拥堵加剧", desc: "全国城市年均拥堵延时指数 1.58，高峰期超 2.0，信控路口效率低下" },
    { icon: "⏱️", title: "传统定时配时", desc: "90% 路口仍采用固定时段配时，无法响应实时车流波动，空等空放严重" },
    { icon: "🏭", title: "碳排放压力", desc: "怠速等待贡献 25% 交通碳排放，低效信控加剧城市碳中和压力" },
    { icon: "📊", title: "数据孤岛严重", desc: "路口数据分散在交管、交委、企业多方，缺乏可信共享与协同治理机制" },
  ];

  pains.forEach((p, i) => {
    const x = 0.6 + i * 3.1;
    // 卡片背景
    slide.addShape(pptx.ShapeType.roundRect, {
      x: x, y: 1.4, w: 2.9, h: 3.2,
      fill: { color: C.cardBg }, rectRadius: 0.12,
      line: { color: C.bg2, width: 1 },
    });
    // 图标
    slide.addText(p.icon, {
      x: x + 0.3, y: 1.7, w: 1, h: 0.7,
      fontSize: 36, align: "left",
    });
    // 标题
    slide.addText(p.title, {
      x: x + 0.3, y: 2.5, w: 2.3, h: 0.5,
      fontFace: F.title, fontSize: 16, bold: true, color: C.primary,
    });
    // 描述
    slide.addText(p.desc, {
      x: x + 0.3, y: 3.1, w: 2.3, h: 1.4,
      fontFace: F.body, fontSize: 12, color: C.text, lineSpacingMultiple: 1.4,
    });
  });

  // 底部市场数据
  slide.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: 5.0, w: 12.1, h: 1.8,
    fill: { color: C.bg2 }, line: { color: C.primary, width: 1 },
  });
  slide.addText("市场规模与机遇", {
    x: 0.9, y: 5.1, w: 4, h: 0.4,
    fontFace: F.title, fontSize: 14, bold: true, color: C.accent,
  });

  const stats = [
    { num: "1,200亿", label: "智慧交通市场规模" },
    { num: "35万+", label: "待智能化路口" },
    { num: "1.58", label: "平均拥堵延时指数" },
    { num: "25%", label: "交通碳排放占比" },
  ];
  stats.forEach((s, i) => {
    const x = 0.9 + i * 3.0;
    slide.addText(s.num, {
      x: x, y: 5.5, w: 2.8, h: 0.6,
      fontFace: F.mono, fontSize: 28, bold: true, color: C.primary, align: "left",
    });
    slide.addText(s.label, {
      x: x, y: 6.1, w: 2.8, h: 0.4,
      fontFace: F.body, fontSize: 12, color: C.textMuted, align: "left",
    });
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第3页：解决方案 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: C.bg2 } });
  slide.addText("整体解决方案架构", {
    x: 0.6, y: 0.2, w: 8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.white, valign: "middle",
  });
  slide.addText("02", {
    x: 12.0, y: 0.2, w: 0.8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.primary, align: "right", valign: "middle",
  });

  // 三层架构
  const layers = [
    {
      title: "感知层 · AI 视觉识别",
      color: C.accent,
      items: ["YOLOv8 目标检测车辆", "ByteTrack 多目标跟踪", "车流量实时统计", "排队长度自动检测"],
    },
    {
      title: "决策层 · 智能配时引擎",
      color: C.primary,
      items: ["LSTM 车流时序预测", "强化学习全局优化", "多路口协同绿波带", "自适应相位切换"],
    },
    {
      title: "治理层 · Web3 可信数据",
      color: C.purple,
      items: ["交通数据上链存证", "分布式路口协同", "低碳通行激励代币", "DAO 开源共建治理"],
    },
  ];

  layers.forEach((layer, i) => {
    const y = 1.3 + i * 1.95;
    // 层背景
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.6, y: y, w: 12.1, h: 1.75,
      fill: { color: C.cardBg }, rectRadius: 0.1,
      line: { color: layer.color, width: 1.5 },
    });
    // 左侧色条
    slide.addShape(pptx.ShapeType.rect, {
      x: 0.6, y: y, w: 0.08, h: 1.75,
      fill: { color: layer.color },
    });
    // 层标题
    slide.addText(layer.title, {
      x: 0.9, y: y + 0.15, w: 5, h: 0.5,
      fontFace: F.title, fontSize: 18, bold: true, color: layer.color,
    });
    // 四个能力点
    layer.items.forEach((item, j) => {
      const x = 0.9 + j * 2.9;
      slide.addShape(pptx.ShapeType.roundRect, {
        x: x, y: y + 0.75, w: 2.7, h: 0.75,
        fill: { color: C.bg2 }, rectRadius: 0.06,
      });
      slide.addText(item, {
        x: x + 0.15, y: y + 0.75, w: 2.4, h: 0.75,
        fontFace: F.body, fontSize: 12, color: C.text, valign: "middle", align: "left",
      });
    });
  });

  // 底部标注
  slide.addText("AI 感知 → 智能决策 → 链上治理 · 三层闭环驱动交通信控自适应", {
    x: 0.6, y: 7.0, w: 12.1, h: 0.4,
    fontFace: F.body, fontSize: 13, color: C.textMuted, align: "center", italic: true,
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第4页：核心技术 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: C.bg2 } });
  slide.addText("核心技术创新", {
    x: 0.6, y: 0.2, w: 8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.white, valign: "middle",
  });
  slide.addText("03", {
    x: 12.0, y: 0.2, w: 0.8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.primary, align: "right", valign: "middle",
  });

  // 左列：AI视觉
  const techs = [
    {
      title: "AI 视觉车流识别",
      color: C.accent,
      desc: "基于 YOLOv8 + ByteTrack 构建实时车流感知管线",
      points: [
        "检测精度 mAP@0.5 达 92.3%",
        "支持 8 方向车流同时跟踪",
        "低功耗边缘部署 (Jetson)",
        "夜间/雨天鲁棒性增强",
      ],
    },
    {
      title: "LSTM 时序流量预测",
      color: C.primary,
      desc: "利用历史流量模式预测未来 5 分钟车流趋势",
      points: [
        "预测准确率 > 87%",
        "滑动窗口 15 分钟历史输入",
        "多路口联合特征提取",
        "支持突发流量自适应",
      ],
    },
    {
      title: "强化学习配时优化",
      color: C.warn,
      desc: "DQN 智能体学习全局最优信号配时策略",
      points: [
        "状态：各路口排队长度 + ETA",
        "动作：延长/缩短/切换相位",
        "奖励：通行率↑ 等待时间↓",
        "多路口协同马尔可夫博弈",
      ],
    },
    {
      title: "Web3 可信数据治理",
      color: C.purple,
      desc: "交通信控数据上链存证，构建可信协同网络",
      points: [
        "路口决策哈希上链存证",
        "绿波带协同验证可追溯",
        "低碳通行代币激励机制",
        "DAO 社区开源共建治理",
      ],
    },
  ];

  techs.forEach((t, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.6 + col * 6.2;
    const y = 1.3 + row * 2.85;

    slide.addShape(pptx.ShapeType.roundRect, {
      x: x, y: y, w: 5.9, h: 2.65,
      fill: { color: C.cardBg }, rectRadius: 0.1,
      line: { color: t.color, width: 1.5 },
    });

    slide.addShape(pptx.ShapeType.rect, {
      x: x, y: y, w: 5.9, h: 0.06, fill: { color: t.color },
    });

    slide.addText(t.title, {
      x: x + 0.3, y: y + 0.15, w: 5.3, h: 0.45,
      fontFace: F.title, fontSize: 17, bold: true, color: t.color,
    });
    slide.addText(t.desc, {
      x: x + 0.3, y: y + 0.62, w: 5.3, h: 0.35,
      fontFace: F.body, fontSize: 12, color: C.textMuted, italic: true,
    });

    t.points.forEach((p, j) => {
      slide.addText("▸ " + p, {
        x: x + 0.3, y: y + 1.05 + j * 0.38, w: 5.3, h: 0.35,
        fontFace: F.body, fontSize: 12, color: C.text,
      });
    });
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第5页：Demo展示 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: C.bg2 } });
  slide.addText("数字孪生 Demo 展示", {
    x: 0.6, y: 0.2, w: 8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.white, valign: "middle",
  });
  slide.addText("04", {
    x: 12.0, y: 0.2, w: 0.8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.primary, align: "right", valign: "middle",
  });

  // 左侧：Demo功能列表
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 1.3, w: 5.5, h: 5.8,
    fill: { color: C.cardBg }, rectRadius: 0.1,
    line: { color: C.bg2, width: 1 },
  });
  slide.addText("Demo 核心功能", {
    x: 0.9, y: 1.5, w: 5, h: 0.5,
    fontFace: F.title, fontSize: 18, bold: true, color: C.accent,
  });

  const features = [
    { name: "路口数字孪生仿真", desc: "2横2纵网格路网 · 4路口实时渲染" },
    { name: "多向车流模拟", desc: "8方向直行 + 左转/右转 · 四车道" },
    { name: "AI 动态配时", desc: "实时车流感知 → 自适应绿灯时长" },
    { name: "绿波带协同", desc: "ETA预测 → 下游路口提前切换绿灯" },
    { name: "红绿灯规范", desc: "红灯停 · 绿灯行 · 黄灯过渡" },
    { name: "数据可视化面板", desc: "通行率/拥堵指数/协同次数" },
    { name: "Web3 数据链", desc: "模拟区块存证 · 哈希验证" },
  ];

  features.forEach((f, i) => {
    const y = 2.1 + i * 0.68;
    slide.addShape(pptx.ShapeType.ellipse, {
      x: 0.9, y: y + 0.08, w: 0.2, h: 0.2,
      fill: { color: C.primary },
    });
    slide.addText(f.name, {
      x: 1.25, y: y, w: 2.2, h: 0.35,
      fontFace: F.body, fontSize: 13, bold: true, color: C.primary, valign: "middle",
    });
    slide.addText(f.desc, {
      x: 3.45, y: y, w: 2.5, h: 0.35,
      fontFace: F.body, fontSize: 11, color: C.text, valign: "middle",
    });
  });

  // 右侧：技术架构图示
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 6.5, y: 1.3, w: 6.2, h: 5.8,
    fill: { color: C.cardBg }, rectRadius: 0.1,
    line: { color: C.bg2, width: 1 },
  });
  slide.addText("系统架构图", {
    x: 6.8, y: 1.5, w: 5, h: 0.5,
    fontFace: F.title, fontSize: 18, bold: true, color: C.primary,
  });

  // 架构层级
  const archLayers = [
    { label: "前端可视化层", items: "HTML5 Canvas · CSS Grid · 实时渲染", color: C.accent },
    { label: "仿真引擎层", items: "车辆物理 · 转弯插值 · 跟车模型", color: C.primary },
    { label: "AI 调度层", items: "ETA预测 · 绿波触发 · 相位切换", color: C.warn },
    { label: "数据存证层", items: "区块生成 · 哈希链 · Merkle树", color: C.purple },
  ];

  archLayers.forEach((a, i) => {
    const y = 2.2 + i * 1.15;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: 6.8, y: y, w: 5.6, h: 0.95,
      fill: { color: C.bg2 }, rectRadius: 0.08,
      line: { color: a.color, width: 1 },
    });
    slide.addShape(pptx.ShapeType.rect, {
      x: 6.8, y: y, w: 0.06, h: 0.95, fill: { color: a.color },
    });
    slide.addText(a.label, {
      x: 7.05, y: y + 0.1, w: 5.2, h: 0.4,
      fontFace: F.title, fontSize: 14, bold: true, color: a.color,
    });
    slide.addText(a.items, {
      x: 7.05, y: y + 0.5, w: 5.2, h: 0.35,
      fontFace: F.mono, fontSize: 11, color: C.textMuted,
    });
  });

  // 底部
  slide.addText("本地预览: http://localhost:8080/index.html", {
    x: 6.8, y: 6.7, w: 5.6, h: 0.35,
    fontFace: F.mono, fontSize: 12, color: C.accent, align: "center",
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第6页：差异化优势 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: C.bg2 } });
  slide.addText("差异化竞争优势", {
    x: 0.6, y: 0.2, w: 8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.white, valign: "middle",
  });
  slide.addText("05", {
    x: 12.0, y: 0.2, w: 0.8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.primary, align: "right", valign: "middle",
  });

  // 对比表格
  const headers = ["维度", "传统定时信控", "本方案 AI + Web3"];
  const rows = [
    { dim: "配时方式", trad: "固定时段定时", ours: "实时感知 · 自适应配时" },
    { dim: "协同能力", trad: "单路口独立运行", ours: "多路口绿波带联动" },
    { dim: "预测能力", trad: "无预测", ours: "LSTM 5分钟流量预测" },
    { dim: "决策优化", trad: "人工经验设定", ours: "强化学习全局最优" },
    { dim: "数据可信", trad: "中心化存储", ours: "区块链存证可追溯" },
    { dim: "激励机制", trad: "无", ours: "低碳通行代币激励" },
    { dim: "治理模式", trad: "封闭式管理", ours: "DAO 开源共建" },
  ];

  // 表头
  const colX = [0.6, 3.6, 7.0];
  const colW = [3.0, 3.4, 5.7];

  slide.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: 1.3, w: 12.1, h: 0.55,
    fill: { color: C.bg2 },
  });
  headers.forEach((h, i) => {
    slide.addText(h, {
      x: colX[i] + 0.2, y: 1.3, w: colW[i] - 0.2, h: 0.55,
      fontFace: F.title, fontSize: 14, bold: true,
      color: i === 2 ? C.accent : C.textMuted, valign: "middle",
    });
  });

  rows.forEach((r, i) => {
    const y = 1.85 + i * 0.62;
    const bgColor = i % 2 === 0 ? C.bg2 : C.cardBg;
    slide.addShape(pptx.ShapeType.rect, {
      x: 0.6, y: y, w: 12.1, h: 0.62,
      fill: { color: bgColor },
    });
    slide.addText(r.dim, {
      x: colX[0] + 0.2, y: y, w: colW[0] - 0.2, h: 0.62,
      fontFace: F.body, fontSize: 13, bold: true, color: C.primary, valign: "middle",
    });
    slide.addText(r.trad, {
      x: colX[1] + 0.2, y: y, w: colW[1] - 0.2, h: 0.62,
      fontFace: F.body, fontSize: 12, color: C.danger, valign: "middle",
    });
    slide.addText("✓ " + r.ours, {
      x: colX[2] + 0.2, y: y, w: colW[2] - 0.2, h: 0.62,
      fontFace: F.body, fontSize: 12, color: C.accent, valign: "middle",
    });
  });

  // 底部总结
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 6.4, w: 12.1, h: 0.7,
    fill: { color: C.cardBg }, rectRadius: 0.08,
    line: { color: C.accent, width: 1.5 },
  });
  slide.addText("核心差异化：AI 实时感知 + 强化学习优化 + Web3 可信治理 · 三重创新构建竞争壁垒", {
    x: 0.8, y: 6.4, w: 11.7, h: 0.7,
    fontFace: F.title, fontSize: 14, bold: true, color: C.accent, align: "center", valign: "middle",
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第7页：落地规划 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 1.0, fill: { color: C.bg2 } });
  slide.addText("落地路径与合作规划", {
    x: 0.6, y: 0.2, w: 8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.white, valign: "middle",
  });
  slide.addText("06", {
    x: 12.0, y: 0.2, w: 0.8, h: 0.6,
    fontFace: F.title, fontSize: 28, bold: true, color: C.primary, align: "right", valign: "middle",
  });

  // 三阶段路线图
  const phases = [
    {
      phase: "Phase 1",
      period: "0-3 个月",
      title: "Demo 验证",
      color: C.accent,
      items: [
        "完成数字孪生仿真 Demo",
        "AI 视觉模型训练验证",
        "单路口自适应配时测试",
        "对接交管局需求调研",
      ],
    },
    {
      phase: "Phase 2",
      period: "3-9 个月",
      title: "试点部署",
      color: C.primary,
      items: [
        "选取 4-8 个路口试点",
        "部署边缘 AI 推理设备",
        "多路口协同绿波验证",
        "Web3 数据链上线运行",
      ],
    },
    {
      phase: "Phase 3",
      period: "9-18 个月",
      title: "规模推广",
      color: C.purple,
      items: [
        "区域级 50+ 路口部署",
        "开源社区生态建设",
        "低碳激励代币发行",
        "DAO 治理机制上线",
      ],
    },
  ];

  phases.forEach((p, i) => {
    const x = 0.6 + i * 4.1;

    // 卡片
    slide.addShape(pptx.ShapeType.roundRect, {
      x: x, y: 1.3, w: 3.9, h: 4.5,
      fill: { color: C.cardBg }, rectRadius: 0.1,
      line: { color: p.color, width: 1.5 },
    });

    // 顶部色带
    slide.addShape(pptx.ShapeType.rect, {
      x: x, y: 1.3, w: 3.9, h: 0.08, fill: { color: p.color },
    });

    // 阶段标签
    slide.addShape(pptx.ShapeType.roundRect, {
      x: x + 0.3, y: 1.55, w: 1.6, h: 0.4,
      fill: { color: p.color }, rectRadius: 0.06,
    });
    slide.addText(p.phase, {
      x: x + 0.3, y: 1.55, w: 1.6, h: 0.4,
      fontFace: F.mono, fontSize: 12, bold: true, color: C.bg, align: "center", valign: "middle",
    });

    slide.addText(p.period, {
      x: x + 2.0, y: 1.55, w: 1.7, h: 0.4,
      fontFace: F.body, fontSize: 12, color: C.textMuted, valign: "middle", align: "right",
    });

    slide.addText(p.title, {
      x: x + 0.3, y: 2.1, w: 3.3, h: 0.5,
      fontFace: F.title, fontSize: 20, bold: true, color: p.color,
    });

    // 分隔线
    slide.addShape(pptx.ShapeType.line, {
      x: x + 0.3, y: 2.7, w: 3.3, h: 0,
      line: { color: C.bg2, width: 1 },
    });

    p.items.forEach((item, j) => {
      slide.addText("▸ " + item, {
        x: x + 0.3, y: 2.9 + j * 0.65, w: 3.3, h: 0.55,
        fontFace: F.body, fontSize: 13, color: C.text, lineSpacingMultiple: 1.3,
      });
    });
  });

  // 底部合作伙伴
  slide.addShape(pptx.ShapeType.roundRect, {
    x: 0.6, y: 6.1, w: 12.1, h: 1.0,
    fill: { color: C.bg2 }, rectRadius: 0.08,
    line: { color: C.primary, width: 1 },
  });
  slide.addText("目标合作伙伴", {
    x: 0.9, y: 6.2, w: 3, h: 0.35,
    fontFace: F.title, fontSize: 13, bold: true, color: C.primary,
  });
  const partners = ["交通管理局", "交委信控中心", "AI 算力供应商", "区块链基础设施", "开源社区", "碳交易平台"];
  partners.forEach((p, i) => {
    const x = 0.9 + i * 2.0;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: x, y: 6.55, w: 1.8, h: 0.4,
      fill: { color: C.cardBg }, rectRadius: 0.06,
    });
    slide.addText(p, {
      x: x, y: 6.55, w: 1.8, h: 0.4,
      fontFace: F.body, fontSize: 10, color: C.text, align: "center", valign: "middle",
    });
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// ===== 第8页：总结 =====
{
  const slide = pptx.addSlide();
  slide.background = { color: C.bg };

  // 大背景渐变效果（用色块模拟）
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.06, fill: { color: C.primary } });

  slide.addText("让每一个路口都学会思考", {
    x: 1.0, y: 1.5, w: 11.3, h: 1.0,
    fontFace: F.title, fontSize: 40, bold: true, color: C.white, align: "center",
  });

  slide.addText("AI 感知 · 智能决策 · 链上治理", {
    x: 1.0, y: 2.6, w: 11.3, h: 0.6,
    fontFace: F.title, fontSize: 22, color: C.primary, align: "center",
  });

  // 三个核心价值
  const values = [
    { num: "30%↓", label: "平均等待时间减少", color: C.accent },
    { num: "25%↑", label: "路口通行效率提升", color: C.primary },
    { num: "100%", label: "数据可信可追溯", color: C.purple },
  ];

  values.forEach((v, i) => {
    const x = 1.5 + i * 3.6;
    slide.addShape(pptx.ShapeType.roundRect, {
      x: x, y: 3.8, w: 3.3, h: 1.8,
      fill: { color: C.cardBg }, rectRadius: 0.12,
      line: { color: v.color, width: 1.5 },
    });
    slide.addText(v.num, {
      x: x, y: 3.95, w: 3.3, h: 0.8,
      fontFace: F.mono, fontSize: 36, bold: true, color: v.color, align: "center", valign: "middle",
    });
    slide.addText(v.label, {
      x: x, y: 4.8, w: 3.3, h: 0.6,
      fontFace: F.body, fontSize: 14, color: C.text, align: "center", valign: "middle",
    });
  });

  // 底部
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 7.2, w: 13.33, h: 0.04, fill: { color: C.accent } });
  slide.addText("感谢聆听 · 期待与您共建智慧交通未来", {
    x: 1.0, y: 6.4, w: 11.3, h: 0.6,
    fontFace: F.title, fontSize: 18, color: C.textMuted, align: "center",
  });

  warnIfSlideHasOverlaps(slide, pptx);
  warnIfSlideElementsOutOfBounds(slide, pptx);
}

// 生成文件
pptx.writeFile({ fileName: "AI_Traffic_Signal_System.pptx" }).then(fileName => {
  console.log("PPT generated: " + fileName);
}).catch(err => {
  console.error("Error:", err);
});
