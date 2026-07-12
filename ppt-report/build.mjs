// 生成《车载蓝牙数字钥匙天线方案分析》汇报 PPT
// 版式：16:9（10 x 5.625 英寸），中文字体统一使用微软雅黑
import pptxgen from "pptxgenjs";

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "数字钥匙团队";
pres.title = "车载蓝牙数字钥匙天线方案分析";

// ---------- 配色（深海军蓝主色 + 橙色强调，呼应汽车电子/射频主题） ----------
const C = {
  navy: "0B1F3A",     // 深色页背景
  navy2: "123A6D",    // 标题深蓝
  blue: "0F62FE",     // 蓝（车端/BLE）
  ice: "CADCFC",      // 冰蓝（深色页文字）
  bg: "F7F9FC",       // 浅色页背景
  card: "FFFFFF",
  cardLine: "E3E9F2",
  orange: "FF6B35",   // 强调橙（天线/手机）
  orangeDk: "C94F1C",
  green: "1A9850",
  greenBg: "EAF6EE",
  red: "D73027",
  redBg: "FBEAE8",
  amber: "E09F3E",
  amberBg: "FBF3E4",
  ink: "1A2332",
  muted: "5C6B7F",
  panel: "EFF3FA",
  panelLine: "D5DFEE",
};
const FONT = "Microsoft YaHei";
const PAGE_W = 10, PAGE_H = 5.625;
const makeShadow = () => ({ type: "outer", color: "1A2A44", blur: 7, offset: 2, angle: 135, opacity: 0.16 });

let pageNo = 1; // 封面为第 1 页
const TOTAL = 12;

// 新建浅色内容页：统一加背景、页眉（栏目词+标题）、页脚
function newSlide(kicker, title) {
  pageNo += 1;
  const s = pres.addSlide();
  s.background = { color: C.bg };
  s.addText(kicker, { x: 0.55, y: 0.28, w: 8.9, h: 0.3, fontFace: FONT, fontSize: 10.5, bold: true, color: C.orange, charSpacing: 2, margin: 0 });
  s.addText(title, { x: 0.55, y: 0.56, w: 8.9, h: 0.55, fontFace: FONT, fontSize: 22, bold: true, color: C.navy2, margin: 0 });
  s.addText("数字钥匙 · 天线方案专题", { x: 0.55, y: 5.28, w: 3.5, h: 0.25, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  s.addText(`${String(pageNo).padStart(2, "0")} / ${TOTAL}`, { x: 8.6, y: 5.28, w: 0.85, h: 0.25, fontFace: FONT, fontSize: 9, color: C.muted, align: "right", margin: 0 });
  return s;
}

// 白色卡片（带阴影与左侧色条）
function card(s, x, y, w, h, accent) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.card }, line: { color: C.cardLine, width: 0.75 }, shadow: makeShadow() });
  if (accent) s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h, fill: { color: accent } });
}

// 数字/文字圆形徽章
function badge(s, x, y, d, text, bgColor, fgColor = "FFFFFF", fontSize = 13) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bgColor } });
  s.addText(text, { x, y, w: d, h: d, fontFace: FONT, fontSize, bold: true, color: fgColor, align: "center", valign: "middle", margin: 0 });
}

// 任意方向线段（自动处理坐标翻转，pptxgenjs 线段默认只画左上到右下）
function seg(s, x1, y1, x2, y2, opt = {}) {
  const x = Math.min(x1, x2), y = Math.min(y1, y2);
  const w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
  const rising = (x2 - x1) * (y2 - y1) < 0; // “/”方向需翻转
  s.addShape(pres.shapes.LINE, { x, y, w, h, flipV: rising, line: { color: opt.color || C.ink, width: opt.width || 1.5, dashType: opt.dash || "solid", endArrowType: opt.arrow || "none", beginArrowType: opt.beginArrow || "none" } });
}

// 曲折天线图形（水平或垂直的折线，模拟 PCB 天线）
function zigzag(s, x, y, len, amp, n, color, vertical = false) {
  const step = len / n;
  for (let i = 0; i < n; i++) {
    const a = (i % 2 === 0) ? -amp : amp;
    const b = (i % 2 === 0) ? amp : -amp;
    if (!vertical) seg(s, x + i * step, y + a, x + (i + 1) * step, y + b, { color, width: 2.5 });
    else seg(s, x + a, y + i * step, x + b, y + (i + 1) * step, { color, width: 2.5 });
  }
}

// 文本段组装（快捷方法：数组转带换行的富文本）
function lines(arr) {
  return arr.map((t, i) => ({ text: t.text, options: { ...t.options, breakLine: i < arr.length - 1 } }));
}

// ============================================================
// S1 封面
// ============================================================
{
  const s = pres.addSlide();
  s.background = { color: C.navy };
  // 右上装饰同心圆（信号涟漪意象）
  [1.0, 1.7, 2.4].forEach((d) => {
    s.addShape(pres.shapes.OVAL, { x: 9.6 - d / 2, y: 0.9 - d / 2, w: d, h: d, fill: { type: "none" }, line: { color: "2E4A77", width: 1 } });
  });
  s.addShape(pres.shapes.OVAL, { x: 9.52, y: 0.82, w: 0.16, h: 0.16, fill: { color: C.orange } });
  // 左下装饰：一横一竖两根曲折天线（呼应双天线正交主题）
  zigzag(s, 0.75, 4.62, 1.5, 0.09, 6, C.orange, false);
  zigzag(s, 0.84, 3.35, 1.0, 0.09, 4, "3E5E8E", true);
  s.addText("技术分析报告 · 数字钥匙系统", { x: 0.72, y: 1.28, w: 6, h: 0.35, fontFace: FONT, fontSize: 12, color: C.ice, charSpacing: 3, margin: 0 });
  s.addText("车载蓝牙数字钥匙天线方案分析", { x: 0.7, y: 1.72, w: 8.8, h: 0.85, fontFace: FONT, fontSize: 33, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("TBOX 板载天线 vs 外置天线的性能差异  ·  蓝牙 6.0 Channel Sounding 为什么必须双天线", {
    x: 0.72, y: 2.62, w: 8.6, h: 0.4, fontFace: FONT, fontSize: 14, color: C.ice, margin: 0,
  });
  s.addText("2026 年 7 月", { x: 0.72, y: 4.98, w: 4, h: 0.3, fontFace: FONT, fontSize: 11, color: "7E96BC", margin: 0 });
}

// ============================================================
// S2 背景：两个核心问题 + 本项目前提
// ============================================================
{
  const s = newSlide("背景", "本次汇报要回答的两个核心问题");
  const qs = [
    { x: 0.55, accent: C.blue, no: "Q1", t: "板载天线 vs 外置天线", d: "蓝牙天线板载在 TBOX 的 PCB 上，与通过同轴线从 TBOX 引出的外置天线相比，两种方式有什么区别？性能差异到底有多大？" },
    { x: 5.1, accent: C.orange, no: "Q2", t: "单天线 vs 双天线", d: "蓝牙 6.0 数字钥匙支持 CS 定位，各家供应商却一致推荐两根天线且垂直布置。背后的原因是什么？只用一根天线会损失什么？" },
  ];
  qs.forEach((q) => {
    card(s, q.x, 1.2, 4.35, 2.55, q.accent);
    badge(s, q.x + 0.28, 1.48, 0.55, q.no, q.accent, "FFFFFF", 14);
    s.addText(q.t, { x: q.x + 1.0, y: 1.5, w: 3.2, h: 0.5, fontFace: FONT, fontSize: 16.5, bold: true, color: C.navy2, valign: "middle", margin: 0 });
    s.addText(q.d, { x: q.x + 0.3, y: 2.25, w: 3.78, h: 1.35, fontFace: FONT, fontSize: 12, color: C.ink, valign: "top", margin: 0, lineSpacing: 20 });
  });
  s.addText("本项目前提条件", { x: 0.55, y: 4.02, w: 3, h: 0.3, fontFace: FONT, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  const chips = ["TBOX 为塑料外壳", "TBOX 布置在仪表台支架上", "蓝牙 6.0 · CS 定位"];
  chips.forEach((t, i) => {
    const x = 0.55 + i * 3.03;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 4.38, w: 2.85, h: 0.55, fill: { color: "E7EEF9" }, line: { color: C.panelLine, width: 0.75 } });
    s.addShape(pres.shapes.OVAL, { x: x + 0.18, y: 4.58, w: 0.14, h: 0.14, fill: { color: C.blue } });
    s.addText(t, { x: x + 0.42, y: 4.38, w: 2.4, h: 0.55, fontFace: FONT, fontSize: 11.5, bold: true, color: C.navy2, valign: "middle", margin: 0 });
  });
}

// ============================================================
// S3 PART1：两种天线架构
// ============================================================
{
  const s = newSlide("PART 1 · 板载 vs 外置", "两种天线架构：差异只在\u201C天线装在哪\u201D");
  // 左：板载
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.18, w: 4.35, h: 3.35, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("方案 A · 板载天线", { x: 0.75, y: 1.3, w: 3.9, h: 0.32, fontFace: FONT, fontSize: 13.5, bold: true, color: C.navy2, margin: 0 });
  // TBOX 塑料外壳（虚线框，强调非金属）
  s.addShape(pres.shapes.RECTANGLE, { x: 0.9, y: 1.78, w: 3.15, h: 1.85, fill: { color: "FFFFFF" }, line: { color: "8FA3C0", width: 1.25, dashType: "dash" } });
  s.addText("TBOX（塑料外壳）", { x: 0.95, y: 1.82, w: 2.0, h: 0.26, fontFace: FONT, fontSize: 9, color: C.muted, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 1.1, y: 2.2, w: 2.75, h: 1.15, fill: { color: "D9EDE0" }, line: { color: C.green, width: 1.25 } });
  s.addText("TBOX PCB 主板", { x: 1.15, y: 3.06, w: 1.6, h: 0.24, fontFace: FONT, fontSize: 8.5, color: "1A6B3A", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 1.3, y: 2.44, w: 0.9, h: 0.5, fill: { color: C.blue } });
  s.addText("BLE 芯片", { x: 1.3, y: 2.44, w: 0.9, h: 0.5, fontFace: FONT, fontSize: 9, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  seg(s, 2.2, 2.69, 2.75, 2.69, { color: C.ink, width: 2 });
  zigzag(s, 2.75, 2.69, 0.85, 0.11, 4, C.orange);
  s.addText("PCB 天线", { x: 2.68, y: 2.9, w: 1.1, h: 0.24, fontFace: FONT, fontSize: 9.5, bold: true, color: C.orangeDk, margin: 0 });
  s.addText("天线位置 = TBOX 安装位置（不可选）", { x: 0.9, y: 3.72, w: 3.7, h: 0.3, fontFace: FONT, fontSize: 10.5, bold: true, color: C.red, margin: 0 });
  s.addText([{ text: "成本最低、无线缆损耗", options: { color: C.green, bold: true } }, { text: "，但天线被 TBOX 绑死在仪表台内", options: { color: C.ink } }], { x: 0.9, y: 4.05, w: 3.8, h: 0.4, fontFace: FONT, fontSize: 10.5, margin: 0 });
  // 右：外置
  s.addShape(pres.shapes.RECTANGLE, { x: 5.1, y: 1.18, w: 4.35, h: 3.35, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("方案 B · 外置天线", { x: 5.3, y: 1.3, w: 3.9, h: 0.32, fontFace: FONT, fontSize: 13.5, bold: true, color: C.navy2, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.35, y: 2.05, w: 2.1, h: 1.6, fill: { color: "FFFFFF" }, line: { color: "8FA3C0", width: 1.25, dashType: "dash" } });
  s.addText("TBOX（塑料外壳）", { x: 5.4, y: 2.09, w: 1.9, h: 0.26, fontFace: FONT, fontSize: 9, color: C.muted, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.55, y: 2.55, w: 0.9, h: 0.5, fill: { color: C.blue } });
  s.addText("BLE 芯片", { x: 5.55, y: 2.55, w: 0.9, h: 0.5, fontFace: FONT, fontSize: 9, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  seg(s, 6.45, 2.8, 7.1, 2.8, { color: C.ink, width: 2 });
  s.addShape(pres.shapes.RECTANGLE, { x: 7.1, y: 2.68, w: 0.32, h: 0.24, fill: { color: "666666" } });
  s.addText("FAKRA 连接器", { x: 6.85, y: 2.98, w: 1.3, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  // 同轴线（折线到右上外置天线）
  seg(s, 7.42, 2.8, 8.05, 2.8, { color: C.ink, width: 3 });
  seg(s, 8.05, 2.8, 8.05, 1.98, { color: C.ink, width: 3 });
  seg(s, 8.05, 1.98, 8.35, 1.98, { color: C.ink, width: 3 });
  s.addText("同轴电缆", { x: 7.5, y: 2.44, w: 0.9, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 8.35, y: 1.72, w: 0.85, h: 0.52, fill: { color: C.orange } });
  s.addText("外置天线", { x: 8.35, y: 1.72, w: 0.85, h: 0.52, fontFace: FONT, fontSize: 9.5, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  s.addText("B柱 / 顶棚等开阔位置", { x: 7.75, y: 1.4, w: 1.65, h: 0.26, fontFace: FONT, fontSize: 9, bold: true, color: C.orangeDk, margin: 0 });
  // 自由辐射弧线
  seg(s, 9.22, 1.85, 9.42, 2.05, { color: C.green, width: 1.5 });
  seg(s, 9.28, 1.7, 9.52, 1.94, { color: C.green, width: 1.5 });
  s.addText("天线位置自由可选（射频视野好）", { x: 5.35, y: 3.72, w: 3.9, h: 0.3, fontFace: FONT, fontSize: 10.5, bold: true, color: C.green, margin: 0 });
  s.addText([{ text: "覆盖均匀", options: { color: C.green, bold: true } }, { text: "，但增加线缆 / 连接器成本与约 2~3 dB 线损", options: { color: C.ink } }], { x: 5.35, y: 4.05, w: 3.95, h: 0.4, fontFace: FONT, fontSize: 10.5, margin: 0 });
  // 底部结论条
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 4.68, w: 8.9, h: 0.48, fill: { color: "E7EEF9" }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("两者射频原理完全相同——本质差异只有一个：天线所处的电磁环境。", { x: 0.55, y: 4.68, w: 8.9, h: 0.48, fontFace: FONT, fontSize: 12, bold: true, color: C.navy2, align: "center", valign: "middle", margin: 0 });
}

// ============================================================
// S4 关键认知：塑料外壳不挡信号，挡的是仪表台环境
// ============================================================
{
  const s = newSlide("PART 1 · 关键认知", "塑料外壳不挡信号，挡信号的是仪表台环境");
  // 左上：认知卡
  card(s, 0.55, 1.18, 4.3, 1.32, C.blue);
  s.addText([
    { text: "塑料对 2.4GHz 电磁波接近透明（插损 < 1 dB）。", options: { bold: true, color: C.navy2 } },
    { text: "真正的衰减来自天线周围的金属环境——仪表台内部对 2.4GHz 而言是一个\u201C半屏蔽腔\u201D。", options: { color: C.ink } },
  ], { x: 0.78, y: 1.32, w: 3.92, h: 1.05, fontFace: FONT, fontSize: 11.5, margin: 0, lineSpacing: 19 });
  // 左下：俯视覆盖示意
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 2.66, w: 4.3, h: 2.35, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("车辆俯视 · 板载天线的覆盖不均问题", { x: 0.75, y: 2.74, w: 3.9, h: 0.28, fontFace: FONT, fontSize: 10.5, bold: true, color: C.navy2, margin: 0 });
  // 车身（俯视，车头朝左）
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 1.45, y: 3.18, w: 2.5, h: 1.35, rectRadius: 0.28, fill: { color: "DCE5F1" }, line: { color: "8FA3C0", width: 1.5 } });
  s.addText("车头", { x: 1.5, y: 3.75, w: 0.55, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  s.addText("车尾", { x: 3.48, y: 3.75, w: 0.55, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, align: "right", margin: 0 });
  // TBOX 位置（仪表台，靠车头）
  s.addShape(pres.shapes.OVAL, { x: 1.95, y: 3.72, w: 0.26, h: 0.26, fill: { color: C.blue } });
  s.addText("TBOX（仪表台支架）", { x: 1.28, y: 4.58, w: 1.9, h: 0.24, fontFace: FONT, fontSize: 8.5, bold: true, color: C.blue, margin: 0 });
  seg(s, 2.08, 4.0, 2.08, 4.56, { color: C.blue, width: 1, dash: "dash" });
  // 前向覆盖好（绿色箭头，穿过前挡）
  seg(s, 1.9, 3.85, 1.0, 3.85, { color: C.green, width: 2.5, arrow: "triangle" });
  s.addText("前向较好\n（经前挡玻璃）", { x: 0.6, y: 3.18, w: 0.82, h: 0.55, fontFace: FONT, fontSize: 8, bold: true, color: C.green, margin: 0 });
  // 后向覆盖弱（红色虚线箭头）
  seg(s, 2.25, 3.85, 4.35, 3.85, { color: C.red, width: 2, dash: "dash", arrow: "triangle" });
  s.addText("后向弱：CCB横梁 / 线束 / 座椅层层遮挡", { x: 2.3, y: 4.08, w: 2.45, h: 0.45, fontFace: FONT, fontSize: 8.5, bold: true, color: C.red, margin: 0 });
  // 右：四个衰减来源
  const rows = [
    { t: "CCB 金属横梁与安装支架", d: "仪表台内最大的反射 / 遮挡体，与 TBOX 紧邻，直接畸变天线方向图", c: C.red },
    { t: "线束、空调箱、屏幕支架", d: "密集金属件吸收与散射信号，形成方向性凹陷", c: C.red },
    { t: "朝车尾方向覆盖差", d: "后门 / 后备箱解锁区信号不稳，体验最先劣化的区域", c: C.amber },
    { t: "TBOX 内部干扰", d: "4G/5G 功放与电源噪声抬升蓝牙底噪，灵敏度劣化", c: C.amber },
  ];
  rows.forEach((r, i) => {
    const y = 1.18 + i * 0.98;
    card(s, 5.05, y, 4.4, 0.86, r.c);
    s.addText(r.t, { x: 5.3, y: y + 0.08, w: 4.0, h: 0.28, fontFace: FONT, fontSize: 12, bold: true, color: C.navy2, margin: 0 });
    s.addText(r.d, { x: 5.3, y: y + 0.38, w: 4.0, h: 0.42, fontFace: FONT, fontSize: 9.5, color: C.muted, margin: 0 });
  });
}

// ============================================================
// S5 对比总表
// ============================================================
{
  const s = newSlide("PART 1 · 对比", "板载 vs 外置：全维度对比");
  const th = (t) => ({ text: t, options: { fill: { color: "E1EAF8" }, color: C.navy2, bold: true, fontFace: FONT, fontSize: 11, valign: "middle" } });
  const td = (t, good) => ({ text: t, options: { fontFace: FONT, fontSize: 10.5, color: good === true ? C.green : good === false ? C.red : C.ink, bold: good !== undefined, valign: "middle" } });
  const dim = (t) => ({ text: t, options: { fontFace: FONT, fontSize: 10.5, bold: true, color: C.navy2, fill: { color: "F0F4FB" }, valign: "middle" } });
  const tableData = [
    [th("对比维度"), th("板载天线"), th("外置天线")],
    [dim("安装位置"), td("与 TBOX 绑定，深居仪表台支架", false), td("自由选择 B柱 / 顶棚等开阔位置", true)],
    [dim("链路损耗"), td("无线缆损耗", true), td("同轴线 + 连接器合计约 2~3 dB")],
    [dim("车周覆盖"), td("前向尚可、后向弱，覆盖不均", false), td("全车覆盖均匀，解锁区稳定", true)],
    [dim("电磁干扰"), td("紧邻 4G 模组 / 电源，底噪抬升", false), td("远离噪声源，灵敏度更好", true)],
    [dim("对 CS 测距"), td("遮挡使多径占主导，相位误差放大", false), td("线缆时延固定，出厂标定一次即可", true)],
    [dim("成本 / 装配"), td("最低，无额外工序", true), td("增加天线 + 线缆 + FAKRA + 布线工时")],
  ];
  s.addTable(tableData, {
    x: 0.55, y: 1.22, w: 8.9, colW: [1.55, 3.67, 3.68],
    border: { pt: 0.75, color: C.cardLine }, fill: { color: "FFFFFF" },
    rowH: 0.47, margin: 0.06,
  });
  s.addText([
    { text: "绿色", options: { color: C.green, bold: true } },
    { text: " = 占优项 / ", options: { color: C.muted } },
    { text: "红色", options: { color: C.red, bold: true } },
    { text: " = 明显短板。板载唯一优势是成本；性能相关维度全部由外置胜出。", options: { color: C.muted } },
  ], { x: 0.55, y: 4.85, w: 8.9, h: 0.3, fontFace: FONT, fontSize: 10, margin: 0 });
}

// ============================================================
// S6 性能本质：位置增益 >> 线缆损耗
// ============================================================
{
  const s = newSlide("PART 1 · 结论", "性能本质：位置增益远大于线缆损耗");
  // 左：损耗对比条形（自绘，向下的损耗条）
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.18, w: 5.15, h: 3.85, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("链路损耗量级对比（以车尾方向 2m 处手机接收为例）", { x: 0.75, y: 1.28, w: 4.8, h: 0.3, fontFace: FONT, fontSize: 11, bold: true, color: C.navy2, margin: 0 });
  // 基准线（0 dB）
  seg(s, 0.95, 1.85, 5.45, 1.85, { color: "9AA8BC", width: 1.25 });
  s.addText("0 dB", { x: 0.6, y: 1.72, w: 0.4, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, align: "right", margin: 0 });
  // 板载损耗条（-8~-15dB，画长条）
  s.addShape(pres.shapes.RECTANGLE, { x: 1.35, y: 1.85, w: 1.3, h: 2.15, fill: { color: C.red } });
  s.addText("仪表台\n环境遮挡\n-8 ~ -15 dB\n朝车尾最差", { x: 1.35, y: 2.15, w: 1.3, h: 1.55, fontFace: FONT, fontSize: 9, bold: true, color: "FFFFFF", align: "center", margin: 0 });
  s.addText("板载天线", { x: 1.3, y: 4.12, w: 1.4, h: 0.28, fontFace: FONT, fontSize: 11, bold: true, color: C.ink, align: "center", margin: 0 });
  // 外置损耗条（-2~-3dB 小条）
  s.addShape(pres.shapes.RECTANGLE, { x: 3.85, y: 1.85, w: 1.1, h: 0.45, fill: { color: "F4A261" } });
  s.addText("线缆+连接器 -2 ~ -3 dB", { x: 3.55, y: 2.38, w: 1.75, h: 0.3, fontFace: FONT, fontSize: 9, bold: true, color: C.orangeDk, align: "center", margin: 0 });
  s.addText("外置天线", { x: 3.7, y: 4.12, w: 1.4, h: 0.28, fontFace: FONT, fontSize: 11, bold: true, color: C.ink, align: "center", margin: 0 });
  // 净收益箭头
  seg(s, 2.75, 3.75, 3.7, 2.5, { color: C.green, width: 2, dash: "dash", arrow: "triangle" });
  s.addText("净收益 5~12 dB\n≈ 覆盖半径提升 1.5~3 倍", { x: 2.62, y: 4.42, w: 3.0, h: 0.55, fontFace: FONT, fontSize: 10.5, bold: true, color: C.green, margin: 0 });
  // 右：建议卡
  s.addText("方案建议", { x: 6.0, y: 1.22, w: 3.45, h: 0.32, fontFace: FONT, fontSize: 13, bold: true, color: C.navy2, margin: 0 });
  const recs = [
    { n: "1", t: "优先外置天线", d: "引出至 B柱 / 顶棚等开阔位置，覆盖收益远大于 2~3 dB 线损", c: C.green },
    { n: "2", t: "若坚持板载", d: "必须实车验证车尾 / 后门解锁区，并优化 TBOX 支架朝向与净空", c: C.amber },
    { n: "3", t: "线缆时延可标定", d: "同轴线引入的是固定群时延，出厂标定一次即可，不影响 CS 精度", c: C.blue },
  ];
  recs.forEach((r, i) => {
    const y = 1.62 + i * 1.15;
    card(s, 6.0, y, 3.45, 1.02, r.c);
    badge(s, 6.2, y + 0.12, 0.36, r.n, r.c, "FFFFFF", 11);
    s.addText(r.t, { x: 6.68, y: y + 0.1, w: 2.6, h: 0.3, fontFace: FONT, fontSize: 12, bold: true, color: C.navy2, margin: 0 });
    s.addText(r.d, { x: 6.68, y: y + 0.42, w: 2.62, h: 0.55, fontFace: FONT, fontSize: 9.5, color: C.muted, margin: 0 });
  });
}

// ============================================================
// S7 PART2：CS 测距原理
// ============================================================
{
  const s = newSlide("PART 2 · 蓝牙 6.0 CS", "CS 如何测距：多频点相位斜率反演距离");
  // 左：设备交互
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.3, w: 4.3, h: 2.5, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.85, y: 1.85, w: 1.25, h: 0.75, fill: { color: C.blue } });
  s.addText("车端 TBOX\nInitiator", { x: 0.85, y: 1.85, w: 1.25, h: 0.75, fontFace: FONT, fontSize: 10, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.3, y: 1.85, w: 1.25, h: 0.75, fill: { color: C.orange } });
  s.addText("手机\nReflector", { x: 3.3, y: 1.85, w: 1.25, h: 0.75, fontFace: FONT, fontSize: 10, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  seg(s, 2.15, 2.05, 3.25, 2.05, { color: C.blue, width: 2, arrow: "triangle" });
  seg(s, 3.25, 2.45, 2.15, 2.45, { color: C.orange, width: 2, arrow: "triangle" });
  s.addText("发送单音 CS Tone（f1 … f72）", { x: 1.55, y: 1.52, w: 2.6, h: 0.26, fontFace: FONT, fontSize: 9, color: C.blue, align: "center", margin: 0 });
  s.addText("同频回发，测往返相位差", { x: 1.55, y: 2.68, w: 2.4, h: 0.26, fontFace: FONT, fontSize: 9, color: C.orangeDk, align: "center", margin: 0 });
  s.addText("在 72 个 1MHz 信道上重复 → 得到\u201C相位 - 频率\u201D曲线", { x: 0.85, y: 3.3, w: 3.8, h: 0.35, fontFace: FONT, fontSize: 10.5, bold: true, color: C.navy2, margin: 0 });
  // 右：相位-频率斜率图
  s.addShape(pres.shapes.RECTANGLE, { x: 5.15, y: 1.3, w: 4.3, h: 2.5, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  seg(s, 5.6, 3.4, 9.15, 3.4, { color: "9AA8BC", width: 1.25 });
  seg(s, 5.6, 1.65, 5.6, 3.4, { color: "9AA8BC", width: 1.25 });
  s.addText("频率 →", { x: 8.45, y: 3.42, w: 0.8, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  s.addText("往返相位差", { x: 5.32, y: 1.42, w: 1.2, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  seg(s, 5.75, 3.2, 8.95, 1.8, { color: C.blue, width: 2.5 });
  [[6.2, 3.0], [6.9, 2.7], [7.7, 2.35], [8.5, 2.0]].forEach(([px, py]) => {
    s.addShape(pres.shapes.OVAL, { x: px - 0.05, y: py - 0.05, w: 0.1, h: 0.1, fill: { color: C.blue } });
  });
  s.addText("斜率 ∝ 距离", { x: 7.55, y: 1.52, w: 1.6, h: 0.28, fontFace: FONT, fontSize: 11.5, bold: true, color: C.navy2, margin: 0 });
  // 底部关键认知条
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 4.05, w: 8.9, h: 1.0, fill: { color: "FFF1E9" }, line: { color: "F4C6AD", width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 4.05, w: 0.07, h: 1.0, fill: { color: C.orange } });
  s.addText([
    { text: "关键认知：RSSI 测的是信号\u201C强度\u201D，CS 测的是信号\u201C相位\u201D。", options: { bold: true, color: C.navy2 } },
    { text: "相位是很\u201C娇气\u201D的物理量——多径叠加、极化失配、方向图零点都会让相位失真，而相位失真直接变成距离误差，不只是\u201C信号弱一点\u201D。", options: { color: C.ink } },
  ], { x: 0.82, y: 4.18, w: 8.4, h: 0.78, fontFace: FONT, fontSize: 11.5, margin: 0, lineSpacing: 19 });
}

// ============================================================
// S8 单天线的三个死穴
// ============================================================
{
  const s = newSlide("PART 2 · 问题分析", "单天线的三个\u201C死穴\u201D");
  const cards = [
    {
      x: 0.55, c: C.red, no: "①", t: "极化失配",
      d: "手机在手里 / 兜里 / 包里，姿态完全随机。交叉极化时直射径最多衰减 20 dB，反射径反而占主导——测出的是反射路径的距离。",
      tag: "最坏 -20 dB",
    },
    {
      x: 3.58, c: C.amber, no: "②", t: "方向图零点（null）",
      d: "任何单天线的方向图都有增益凹陷。手机落在 null 方向时不仅信号弱，相位响应还剧烈非线性。AN1493：≥ -15 dBc 的零点是已知离群点来源。",
      tag: "null = 测距盲区",
    },
    {
      x: 6.61, c: C.blue, no: "③", t: "多径无\u201C第二视角\u201D",
      d: "停车场是强多径环境（车身钣金 / 地面 / 旁车反射）。单天线只有一条观测通道，算法无从分辨直射径与反射径，多径误差无法消除。",
      tag: "无法甄别直射径",
    },
  ];
  cards.forEach((k) => {
    card(s, k.x, 1.2, 2.84, 3.35, k.c);
    s.addText(k.no + " " + k.t, { x: k.x + 0.22, y: 1.38, w: 2.45, h: 0.34, fontFace: FONT, fontSize: 14, bold: true, color: C.navy2, margin: 0 });
    s.addShape(pres.shapes.RECTANGLE, { x: k.x + 0.22, y: 1.82, w: 1.75, h: 0.4, fill: { color: k.c === C.amber ? C.amberBg : k.c === C.red ? C.redBg : "E7EEF9" } });
    s.addText(k.tag, { x: k.x + 0.22, y: 1.82, w: 1.75, h: 0.4, fontFace: FONT, fontSize: 10.5, bold: true, color: k.c === C.amber ? "9A6A17" : k.c === C.red ? C.red : C.navy2, align: "center", valign: "middle", margin: 0 });
    s.addText(k.d, { x: k.x + 0.22, y: 2.4, w: 2.42, h: 2.0, fontFace: FONT, fontSize: 10.5, color: C.ink, margin: 0, lineSpacing: 18 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 4.72, w: 8.9, h: 0.48, fill: { color: "E7EEF9" }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("实验室里对准姿态能测得很准 ≠ 用户手机在裤兜里也能测得准。", { x: 0.55, y: 4.72, w: 8.9, h: 0.48, fontFace: FONT, fontSize: 12, bold: true, color: C.navy2, align: "center", valign: "middle", margin: 0 });
}

// ============================================================
// S9 双天线垂直布置
// ============================================================
{
  const s = newSlide("PART 2 · 供应商方案", "双天线垂直布置：一次解决三个问题");
  // 左：PCB 布置示意
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.2, w: 4.3, h: 3.5, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.95, y: 1.5, w: 3.2, h: 2.6, fill: { color: "D9EDE0" }, line: { color: C.green, width: 1.5 } });
  s.addText("天线板 PCB", { x: 1.1, y: 3.82, w: 1.2, h: 0.26, fontFace: FONT, fontSize: 9, bold: true, color: "1A6B3A", margin: 0 });
  // 天线1：水平（左上）
  zigzag(s, 1.2, 1.92, 1.15, 0.1, 5, C.orange);
  s.addText("天线 1（水平极化）", { x: 1.08, y: 2.1, w: 1.6, h: 0.24, fontFace: FONT, fontSize: 9, bold: true, color: C.orangeDk, margin: 0 });
  // 天线2：垂直（右侧）
  zigzag(s, 3.72, 2.5, 1.35, 0.1, 5, C.blue, true);
  s.addText("天线 2（垂直极化）", { x: 2.8, y: 3.86, w: 1.35, h: 0.24, fontFace: FONT, fontSize: 8.5, bold: true, color: C.blue, margin: 0 });
  // 90° 标注
  s.addText("90°", { x: 2.85, y: 1.98, w: 0.6, h: 0.3, fontFace: FONT, fontSize: 13, bold: true, color: C.red, margin: 0 });
  seg(s, 2.62, 2.02, 2.62, 2.3, { color: C.red, width: 1.5 });
  seg(s, 2.62, 2.3, 2.95, 2.3, { color: C.red, width: 1.5 });
  // SoC 与 RF 开关
  s.addShape(pres.shapes.RECTANGLE, { x: 1.5, y: 2.75, w: 0.85, h: 0.55, fill: { color: C.blue } });
  s.addText("BLE SoC", { x: 1.5, y: 2.75, w: 0.85, h: 0.55, fontFace: FONT, fontSize: 9, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 2.6, y: 2.85, w: 0.55, h: 0.36, fill: { color: "666666" } });
  s.addText("RF开关", { x: 2.6, y: 2.85, w: 0.55, h: 0.36, fontFace: FONT, fontSize: 8, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
  seg(s, 2.35, 3.02, 2.6, 3.02, { color: C.ink, width: 1.5 });
  seg(s, 3.15, 2.95, 3.6, 2.6, { color: C.ink, width: 1.25 });
  seg(s, 2.9, 2.85, 1.9, 2.05, { color: C.ink, width: 1.25 });
  // 间距标注
  seg(s, 1.35, 3.5, 3.4, 3.5, { color: C.muted, width: 1, dash: "dash" });
  s.addText("间距 ≥ λ/4 ≈ 3 cm", { x: 1.35, y: 3.56, w: 1.7, h: 0.24, fontFace: FONT, fontSize: 8.5, color: C.muted, margin: 0 });
  s.addText("板载或外置天线盒内布置同理", { x: 0.75, y: 4.32, w: 3.9, h: 0.28, fontFace: FONT, fontSize: 9.5, color: C.muted, margin: 0 });
  // 右：三重收益
  const bens = [
    { t: "① 极化分集（最重要）", d: "两根天线极化正交，手机任意姿态下总有一根与它极化接近对齐，消除交叉极化盲区", bg: "E7EEF9", fg: C.navy2 },
    { t: "② 零点互补", d: "垂直布置让两根天线的方向图 null 朝向相反，一根的盲区正好被另一根覆盖", bg: C.greenBg, fg: "1A6B3A" },
    { t: "③ 空间分集", d: "≥ λ/4 间距使两处多径衰落相互独立，算法可以从两条观测中甄别直射径", bg: "FFF1E9", fg: C.orangeDk },
  ];
  bens.forEach((b, i) => {
    const y = 1.2 + i * 1.05;
    s.addShape(pres.shapes.RECTANGLE, { x: 5.05, y, w: 4.4, h: 0.92, fill: { color: b.bg } });
    s.addText(b.t, { x: 5.28, y: y + 0.08, w: 4.0, h: 0.3, fontFace: FONT, fontSize: 12.5, bold: true, color: b.fg, margin: 0 });
    s.addText(b.d, { x: 5.28, y: y + 0.4, w: 4.0, h: 0.48, fontFace: FONT, fontSize: 10, color: C.ink, margin: 0 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.05, y: 4.38, w: 4.4, h: 0.62, fill: { color: "FFFFFF" }, line: { color: C.cardLine, width: 0.75 } });
  s.addText([
    { text: "Silicon Labs AN1493：", options: { bold: true, color: C.navy2 } },
    { text: "\u201C极化分集是高 CS 精度最重要的特性，比空间分集更重要。\u201D", options: { italic: true, color: C.muted } },
  ], { x: 5.25, y: 4.38, w: 4.05, h: 0.62, fontFace: FONT, fontSize: 9.5, valign: "middle", margin: 0 });
}

// ============================================================
// S10 N_AP 天线路径机制
// ============================================================
{
  const s = newSlide("PART 2 · 协议机制", "这不是私有玩法：蓝牙 6.0 原生支持天线路径 N_AP");
  const panels = [
    { x: 0.55, t: "单天线：1 条路径", tc: C.red, note: "只有 1 个观测视角\n被污染 = 没有备份", car: 1, ph: 1 },
    { x: 3.58, t: "车端双天线：2 条路径", tc: C.amber, note: "2 个视角互为备份\n离群点可被剔除", car: 2, ph: 1 },
    { x: 6.61, t: "双方双天线：4 条路径", tc: C.green, note: "4 个视角，精度最优\n（规范上限，旗舰手机已支持）", car: 2, ph: 2 },
  ];
  panels.forEach((p) => {
    s.addShape(pres.shapes.RECTANGLE, { x: p.x, y: 1.2, w: 2.84, h: 3.0, fill: { color: "FFFFFF" }, line: { color: C.cardLine, width: 0.75 }, shadow: makeShadow() });
    s.addText(p.t, { x: p.x + 0.15, y: 1.34, w: 2.55, h: 0.3, fontFace: FONT, fontSize: 12, bold: true, color: p.tc, align: "center", margin: 0 });
    // 节点坐标
    const leftX = p.x + 0.55, rightX = p.x + 2.15, midY = 2.65;
    const carYs = p.car === 1 ? [midY] : [midY - 0.42, midY + 0.42];
    const phYs = p.ph === 1 ? [midY] : [midY - 0.42, midY + 0.42];
    carYs.forEach((cy) => {
      phYs.forEach((py) => seg(s, leftX + 0.12, cy, rightX - 0.12, py, { color: "8593A8", width: 1.5 }));
    });
    carYs.forEach((cy) => badge(s, leftX - 0.14, cy - 0.14, 0.28, "", C.blue));
    phYs.forEach((py) => badge(s, rightX - 0.14, py - 0.14, 0.28, "", C.orange));
    s.addText(`车端 ×${p.car}`, { x: leftX - 0.5, y: 3.42, w: 1.0, h: 0.26, fontFace: FONT, fontSize: 9, bold: true, color: C.blue, align: "center", margin: 0 });
    s.addText(`手机 ×${p.ph}`, { x: rightX - 0.5, y: 3.42, w: 1.0, h: 0.26, fontFace: FONT, fontSize: 9, bold: true, color: C.orangeDk, align: "center", margin: 0 });
    s.addText(p.note, { x: p.x + 0.15, y: 3.7, w: 2.55, h: 0.5, fontFace: FONT, fontSize: 9, color: p.tc, align: "center", margin: 0 });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 4.45, w: 8.9, h: 0.72, fill: { color: "E7EEF9" }, line: { color: C.panelLine, width: 0.75 } });
  s.addText([
    { text: "规范细节：", options: { bold: true, color: C.navy2 } },
    { text: "PBR 的每个 Mode-2 步骤中，CS Tone 依次通过每条天线路径各交换一次，顺序由 DRBG 随机化（防攻击）；算法层获得每条路径独立的 IQ 相位数据，相当于多个\u201C视角\u201D看同一段距离，可剔除被多径 / 极化污染的通道。", options: { color: C.ink } },
  ], { x: 0.8, y: 4.5, w: 8.45, h: 0.64, fontFace: FONT, fontSize: 10, margin: 0, lineSpacing: 16 });
}

// ============================================================
// S11 量化：单天线 vs 双天线
// ============================================================
{
  const s = newSlide("PART 2 · 性能量化", "只用一根天线，性能到底差多少");
  // 左：自绘误差柱状图
  s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 1.2, w: 4.75, h: 3.5, fill: { color: C.panel }, line: { color: C.panelLine, width: 0.75 } });
  s.addText("测距误差对比（90% 分位 · 手机随机姿态 + 多径环境）", { x: 0.75, y: 1.3, w: 4.4, h: 0.3, fontFace: FONT, fontSize: 10.5, bold: true, color: C.navy2, margin: 0 });
  const baseY = 4.2, unitH = 0.72; // 每米对应高度
  seg(s, 1.0, baseY, 5.1, baseY, { color: "9AA8BC", width: 1.25 });
  [1, 2, 3].forEach((m) => {
    seg(s, 1.0, baseY - m * unitH, 5.1, baseY - m * unitH, { color: "DDE3EC", width: 0.75 });
    s.addText(`${m} m`, { x: 0.6, y: baseY - m * unitH - 0.11, w: 0.36, h: 0.22, fontFace: FONT, fontSize: 8, color: C.muted, align: "right", margin: 0 });
  });
  const bars = [
    { x: 1.35, v: 2.5, c: C.red, lab: "单天线\n1 路径", v2: "1~3 m\n且有离群点" },
    { x: 2.75, v: 1.0, c: "F4A261", lab: "双天线\n2 路径", v2: "≈ 1 m" },
    { x: 4.15, v: 0.4, c: C.green, lab: "双方双天线\n4 路径", v2: "0.3~0.5 m" },
  ];
  bars.forEach((b) => {
    s.addShape(pres.shapes.RECTANGLE, { x: b.x, y: baseY - b.v * unitH, w: 0.75, h: b.v * unitH, fill: { color: b.c } });
    s.addText(b.v2, { x: b.x - 0.35, y: baseY - b.v * unitH - 0.52, w: 1.45, h: 0.5, fontFace: FONT, fontSize: 8.5, bold: true, color: b.c === "F4A261" ? C.orangeDk : b.c, align: "center", margin: 0 });
    s.addText(b.lab, { x: b.x - 0.35, y: baseY + 0.06, w: 1.45, h: 0.5, fontFace: FONT, fontSize: 9, bold: true, color: C.ink, align: "center", margin: 0 });
  });
  s.addText("综合 SIG / Silicon Labs / NXP 公开实测的典型量级，具体随环境与算法而异", { x: 0.75, y: 4.78, w: 4.5, h: 0.26, fontFace: FONT, fontSize: 8, color: C.muted, margin: 0 });
  // 右：影响维度
  const rows = [
    { t: "用户体验", a: "解锁边界抖动、迎宾误触发、\u201C站车边不解锁\u201D", b: "解锁 / 闭锁边界清晰稳定，体验对标 UWB", c: C.red },
    { t: "安全性（防中继）", a: "测距噪声大 → 判距阈值被迫放宽 → 安全余量缩水", b: "测距置信度高，阈值可收紧，中继检测更可靠", c: C.amber },
    { t: "增量成本", a: "—", b: "仅 +1 根天线 +1 颗 RF 开关（几美分级），性价比极高", c: C.green },
  ];
  rows.forEach((r, i) => {
    const y = 1.2 + i * 1.22;
    card(s, 5.5, y, 3.95, 1.1, r.c);
    s.addText(r.t, { x: 5.72, y: y + 0.08, w: 3.55, h: 0.28, fontFace: FONT, fontSize: 11.5, bold: true, color: C.navy2, margin: 0 });
    s.addText(lines([
      { text: "单天线：" + r.a, options: { color: r.a === "—" ? C.muted : C.red, fontSize: 9 } },
      { text: "双天线：" + r.b, options: { color: C.green, fontSize: 9 } },
    ]), { x: 5.72, y: y + 0.38, w: 3.6, h: 0.68, fontFace: FONT, margin: 0, lineSpacing: 14 });
  });
}

// ============================================================
// S12 总结（深色收尾）
// ============================================================
{
  pageNo += 1;
  const s = pres.addSlide();
  s.background = { color: C.navy };
  s.addText("结论与建议", { x: 0.7, y: 0.55, w: 8.6, h: 0.6, fontFace: FONT, fontSize: 26, bold: true, color: "FFFFFF", margin: 0 });
  const items = [
    {
      n: "1", t: "位置决定性能，优先外置天线",
      d: "塑料外壳本身不挡信号，但仪表台支架位置的金属环境（CCB 横梁 / 线束 / 屏幕支架）朝车尾方向附加 8~15 dB 损耗。外置天线 2~3 dB 线损换来覆盖均匀，净收益显著，且线缆时延可一次性标定。",
    },
    {
      n: "2", t: "CS 双天线正交 = 量产可用的最低硬件门槛",
      d: "CS 靠相位测距，单天线在交叉极化 / 方向图零点 / 强多径下必然出现米级跳变。双天线垂直布置（极化分集 + 零点互补 + 空间分集）配合蓝牙 6.0 原生的多天线路径机制，把精度从\u201C1~3 m 带离群点\u201D收敛到\u201C0.3~1 m 稳定\u201D。",
    },
    {
      n: "3", t: "设计与验证要点",
      d: "极化正交 90°、间距 ≥ λ/4（约 3cm）、天线群时延平坦度 < 1 ns、方向图避免 ≥ -15 dBc 深零点；验证采用转台旋转 + 多距离点 + 交叉极化姿态遍历 + 人体遮挡，统计 90% 分位误差与离群率，而非只看均值。",
    },
  ];
  items.forEach((it, i) => {
    const y = 1.42 + i * 1.18;
    badge(s, 0.72, y + 0.05, 0.42, it.n, C.orange, "FFFFFF", 13);
    s.addText(it.t, { x: 1.32, y, w: 8.0, h: 0.34, fontFace: FONT, fontSize: 14.5, bold: true, color: "FFFFFF", margin: 0 });
    s.addText(it.d, { x: 1.32, y: y + 0.36, w: 8.0, h: 0.72, fontFace: FONT, fontSize: 10, color: C.ice, margin: 0, lineSpacing: 15.5 });
  });
  s.addText("数据来源：Bluetooth SIG Core Spec v6.0 · Silicon Labs AN1493 · NXP AN14865 · TI SWRA791 · u-blox 公开技术资料（数值为工程典型量级，以实车测试为准）", {
    x: 0.72, y: 5.12, w: 8.6, h: 0.3, fontFace: FONT, fontSize: 8.5, color: "7E96BC", margin: 0,
  });
}

await pres.writeFile({ fileName: "e:/web-summarize/蓝牙数字钥匙天线方案汇报.pptx" });
console.log("PPT 生成完成");
