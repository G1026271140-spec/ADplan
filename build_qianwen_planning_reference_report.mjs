import fs from "node:fs/promises";
import { FileBlob, Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const OUTPUT_DIR = "outputs/qianwen-test-20260523";
const OUTPUT_FILE = `${OUTPUT_DIR}/千问测试_策划参考值评估报告.xlsx`;
const AUDIT_DATE = "2026-05-23";

const moduleRows = [
  ["整体创意", 0.3, 65, 19.5, "中等偏高可参考", "AI 生活决策陪伴、生活择学家、遇事不决找千问的方向成立，但与 AI 生活助手、AI 未来生活、内容平台消费决策闭环有明显可参考关系。", "保留“择学家”资产，弱化泛 AI 助手表述，把千问独有的阿里生态数据、可信决策过程和生活场景模板写实。"],
  ["洞察文案", 0.3, 72, 21.6, "高可参考", "选择困难、决策疲劳、信息过载、比价焦虑、害怕选错等表达，与公开和本地案例中的 choice overload、情绪消费、降低决策成本高度接近。", "保留用户痛点，但把洞察从“大家都选择困难”推进到“千问如何让选择过程可验证、可托付、少内耗”。"],
  ["视觉设计", 0.3, 45, 13.5, "低到中等可参考", "当前仅能从 PPT 文本、版式描述和图片占位推断；竞品表格、AI/生活场景图示、PPT 信息图表达较常规，尚未看到明确原创主视觉或 IP 形象。", "补充主视觉、IP 或场景化视觉系统，再单独进行视觉参考评估；避免直接套用 AI 科技蓝、未来生活展厅、平台通案式信息图。"],
  ["活动创新", 0.1, 58, 5.8, "中等可参考", "预热、爆发、延续三阶段完整，但互动机制还偏概念化；出行、购物、吃喝三场景与 AI 测试、AIGC 任务、搜索决策闭环案例有可参考关系。", "把三大场景改成可执行任务链：提问模板、决策报告、真实优惠/榜单/路线/餐饮联动和分享激励。"],
];

const internalRows = [
  ["整体创意", "概念定位", 0.35, 68, "“生活择学家”比通用 AI 助手更有记忆点。", "继续强化"],
  ["整体创意", "人群与场景适配", 0.25, 66, "18-35 城市青年、购物/吃喝/出行场景匹配，但仍偏常规生活决策场景。", "场景细分"],
  ["整体创意", "品牌资产沉淀", 0.2, 62, "有口号和行为号召，尚缺可长期复用的产品化资产。", "补资产"],
  ["整体创意", "差异化壁垒", 0.2, 61, "阿里生态可成为壁垒，但提案中还未转化为具体体验。", "写实化"],
  ["洞察文案", "消费者分析相似程度", 0.35, 76, "信息过载、比价、选择太多导致焦虑，是高频洞察。", "重写深层洞察"],
  ["洞察文案", "痛点与需求表达", 0.3, 74, "去噪提纯、优中选优、放心托付与 AI 购物/生活助手叙事接近。", "保留但具体化"],
  ["洞察文案", "核心口号", 0.2, 68, "“选择，不必是一场内耗”有效但较通用；“人人都是择学家”更有资产潜力。", "保留择学家"],
  ["洞察文案", "证据引用结构", 0.15, 70, "用多份消费洞察报告支撑，结构完整，但缺少品牌自有数据。", "加自有数据"],
  ["视觉设计", "PPT 风格", 0.3, 45, "竞品表格、SWOT、阶段图是常规策略 PPT 表达。", "重做模板层级"],
  ["视觉设计", "使用元素/IP 形象", 0.25, 35, "未明确提供独立 IP 形象或可沉淀符号。", "新增 IP/符号"],
  ["视觉设计", "主视觉/KV", 0.3, 40, "未看到完整 KV，只能判定为资料不足下的低到中等参考值。", "补 KV 后复评"],
  ["视觉设计", "设计相关图与信息图", 0.15, 58, "表格与阶段图信息完整，但视觉识别度有限。", "提升视觉识别"],
  ["活动创新", "参与机制", 0.45, 55, "三阶段与三场景存在，但用户动作、激励和反馈闭环不足。", "补任务链"],
  ["活动创新", "场景落地", 0.3, 62, "出行、购物、吃喝符合千问定位，具备落地基础。", "做成模板化场景"],
  ["活动创新", "转化与沉淀", 0.25, 55, "缺少品牌合作、媒体排期、预算和指标，难以沉淀。", "补资源计划"],
];

const caseRows = [
  ["L01", "本地", "纳入评分", "AI 生活决策 选择困难 消费决策 营销案例", "抖音科技大事件IPAI未来合伙人", "抖音", "local://e74886de22df3821#chunk-1", "local_cases", "AI 5.0、AI 未来生活、AI 体验店、AI 对话等主题，与千问从工具走向生活陪伴的创意路径接近。", "整体创意 / 视觉设计", "高", "是", ""],
  ["L02", "本地", "纳入评分", "AI 助手 生活场景 消费决策 种草 比价 活动机制", "快手2026CNY招商项目通案", "快手", "local://cb710d96f7531208#chunk-4", "local_cases", "AIGC 玩转 CNY、AI 测试下一站、AR/AIGC 互动道具、任务激励，与千问三场景体验和 AI 决策任务有参考关系。", "活动创新 / 视觉设计", "中高", "是", ""],
  ["L03", "本地", "纳入评分", "AI 助手 生活场景 消费决策 种草 比价 活动机制", "2026小红书平台营销通案", "小红书", "local://c8cd02a8e4886aa7#chunk-14", "local_cases", "搜索推广、AIGC 拓词、搜索首选小红书、内容到交易闭环，与千问想切入消费决策路径相近。", "整体创意 / 活动创新", "中高", "是", ""],
  ["L04", "本地", "纳入评分", "选择困难 决策疲劳 年轻人 情绪内耗 营销洞察 文案", "西湖市集丨抖音商城溜达节招商方案", "抖音商城", "local://d32c122e0296c6bd#chunk-1", "local_cases", "情绪消费、年轻人压力、线下市集与内容种草，能支撑“内耗/情绪/生活方式”洞察的可参考关系。", "洞察文案 / 整体创意", "中高", "是", ""],
  ["W01", "网络", "纳入评分", "VML KitKat Snap Decisions decision fatigue campaign", "Snap Decisions", "KitKat / VML", "https://www.vml.com/work/snap-decisions", "vml.com", "以掰 KitKat 替用户做选择，直接回应 decision fatigue；与千问“选择不必内耗”的洞察高度相关。", "洞察文案 / 活动创新", "高", "是", ""],
  ["W02", "网络", "纳入评分", "VML HungerStation Find My Craving AI decision fatigue campaign", "The Subconscious Order / Find My Craving", "HungerStation / VML", "https://www.vml.com/work/the-subconscious-order", "vml.com", "用 AI 和眼动识别帮助用户决定吃什么，压缩点餐决策链路；与千问吃喝场景、AI 决策助手方向接近。", "整体创意 / 活动创新", "高", "是", ""],
  ["W03", "网络", "纳入评分", "IAB AI shopping journey consumer decision assistant report", "When AI Guides the Shopping Journey", "IAB / Talk Shoppe", "https://www.iab.com/insights/when-ai-guides-the-shopping-journey/", "iab.com", "AI 帮助消费者研究、比较、缩小选择并建立信心；可作为千问消费决策场景的行业背景证据。", "洞察文案 / 整体创意", "中高", "是", ""],
  ["W04", "网络", "纳入评分", "AI shopping assistant decision paralysis personalization quiz", "How Zox Used AI to Solve Decision Paralysis for 50,000 Shoppers", "Zox / Octane AI", "https://www.octaneai.com/case-studies/zox", "octaneai.com", "用问答和 AI 个性化推荐降低决策瘫痪，证明“问答式选择辅助”已是成熟电商体验路径。", "活动创新 / 洞察文案", "中", "是", ""],
  ["L05", "本地", "候选参考", "AI 助手 生活场景 消费决策 种草 比价 活动机制", "Keep广告合作案例", "Keep", "local://ade0c955f5e7d66e#chunk-5", "local_cases", "在线/线下挑战、徽章、任务打卡可参考，但与 AI 生活决策关联弱于前四项。", "活动机制", "中", "否", "候选，未纳入评分"],
  ["L06", "本地", "候选参考", "AI 生活决策 选择困难 消费决策 营销案例", "F24 Keep workshop 让营销动起来", "Keep", "local://976da889cd899638#chunk-2", "local_cases", "用户分层、快速消费决策、复购价值可作背景参考。", "洞察文案", "中", "否", "候选，未纳入评分"],
  ["W05", "网络", "候选参考", "AI shopping assistant consumer decision case study", "AI Shopping Assistant Case Study", "DreamzTech", "https://www.dreamztech.com/ai-shopping-assistant-ecommerce-case-study/", "dreamztech.com", "AI 购物助手、电商个性化推荐和结账引导案例，偏产品实施，营销创意关联较弱。", "活动创新", "中", "否", "候选，未纳入评分"],
  ["W06", "网络", "候选参考", "Visa agentic commerce AI shopping assistant consumer research", "Earning consumer trust in the age of agentic commerce", "Visa", "https://corporate.visa.com/content/dam/VCOM/corporate/products/documents/earning-consumer-trust-in-the-age-of-agentic-commerce.pdf", "visa.com", "AI 助手重塑购买旅程和信任关系，可作趋势背景。", "洞察文案", "中", "否", "候选，未纳入评分"],
];

const suggestionRows = [
  ["洞察文案", "选择困难、决策疲劳、信息过载是高频表达，当前文案容易落入通用 AI 助手/消费决策洞察。", "从“大家都纠结”升级到“千问让选择变得可验证”。", "把三类焦虑拆成可体验承诺：信息去噪、方案对比、风险提示、可信来源。", "选择，不必是一场内耗；每一步选择，都有依据。", "高"],
  ["核心概念", "“生活择学家”有资产潜力，但与 AI 生活陪伴、智能消费助手的行业方向仍接近。", "把“择学家”从口号变成玩法和身份。", "设置择学家等级、选择报告、场景模板、用户成就卡，让用户使用后获得可分享资产。", "人人都是择学家；千问给你一份选择理由书。", "高"],
  ["活动机制", "预热/爆发/延续有框架，但缺少用户真正做什么、得到什么、如何扩散。", "三场景都设计成任务闭环。", "出行生成路线二选一，购物生成比价解释卡，吃喝生成今日不纠结菜单；每个结果页带分享和复用入口。", "遇事不决，先问千问；问完不是答案，是一套可执行选择。", "高"],
  ["视觉设计", "当前未见明确原创 KV/IP，视觉参考值只能低置信评估。", "先补一套可沉淀视觉系统再复评。", "主视觉可围绕“选择分岔路/决策罗盘/生活选择台”建立，不直接使用通用 AI 蓝色科技感或平台通案式展厅。", "生活选择台：把购物、吃喝、出行三类选择放进同一个决策界面。", "中"],
  ["PPT表达", "竞品表、SWOT、洞察页信息密集，策略逻辑有但阅读负担较重。", "把分析页压缩为“痛点-机会-千问解法”。", "每个页面只保留一个判断句，数据引用放脚注，阶段页用用户行为流而不是大段说明。", "痛点：选不动；机会：需要可信决策；解法：千问给出可解释选择。", "中"],
  ["品牌合作", "品牌合作、媒体排期、预算资源未明确提供，影响完整报告判断。", "补充可调用的生态资源。", "列出饿了么/高德/淘宝/飞猪/本地生活等入口是否可用，明确每个入口承担拉新、体验、转化还是复访。", "千问不是单点回答，而是阿里生态里的生活选择入口。", "高"],
  ["判断边界", "当前报告是策划参考值评估，不作法律责任或权利归属判断。", "在正式对外版本中保留温和措辞。", "统一使用“可参考关系、参考值、可复用程度、需转化表达”，避免强刺激词。", "本报告用于优化策划原创度和可执行性。", "高"],
];

const totalScore = moduleRows.reduce((sum, row) => sum + row[3], 0).toFixed(1);

function writeRows(sheet, startRow, rows) {
  const width = Math.max(...rows.map((row) => row.length));
  const normalized = rows.map((row) => [...row, ...Array(width - row.length).fill("")]);
  const endCol = colName(width);
  sheet.getRange(`A${startRow}:${endCol}${startRow + normalized.length - 1}`).values = normalized;
  return { width, height: normalized.length };
}

function colName(n) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function title(sheet, titleText, subtitle) {
  sheet.getRange("A1:M1").merge();
  sheet.getRange("A1").values = [[titleText]];
  sheet.getRange("A1").format.font.bold = true;
  sheet.getRange("A1").format.font.size = 16;
  sheet.getRange("A1").format.fill.color = "#1F4E78";
  sheet.getRange("A1").format.font.color = "#FFFFFF";
  sheet.getRange("A2:M2").merge();
  sheet.getRange("A2").values = [[subtitle]];
  sheet.getRange("A2").format.fill.color = "#D9EAF7";
  sheet.getRange("A2").format.font.color = "#1F4E78";
}

function header(sheet, row, width) {
  const range = sheet.getRange(`A${row}:${colName(width)}${row}`);
  range.format.font.bold = true;
  range.format.fill.color = "#E2F0D9";
  range.format.font.color = "#17365D";
}

function widths(sheet, values) {
  values.forEach((value, index) => {
    sheet.getRange(`${colName(index + 1)}:${colName(index + 1)}`).format.columnWidth = value;
  });
}

function common(sheet, lastCol) {
  sheet.getRange(`A:${lastCol}`).format.font.name = "Microsoft YaHei";
  sheet.getRange(`A:${lastCol}`).format.font.size = 10;
  sheet.getRange(`A:${lastCol}`).format.wrapText = true;
  sheet.getUsedRange().format.verticalAlignment = "top";
}

function colorLabels(sheet, start, end, col) {
  for (let row = start; row <= end; row += 1) {
    const value = sheet.getRange(`${col}${row}`).values?.[0]?.[0] ?? "";
    const cell = sheet.getRange(`${col}${row}`);
    if (String(value).includes("高")) cell.format.fill.color = "#F8CBAD";
    else if (String(value).includes("中")) cell.format.fill.color = "#FFF2CC";
    else cell.format.fill.color = "#DDEBF7";
  }
}

await fs.mkdir(OUTPUT_DIR, { recursive: true });

const workbook = Workbook.create();

const scoreSheet = workbook.worksheets.add("策划参考值评估");
title(scoreSheet, "策划参考值评估 - 千问测试", "基于用户PPT解析、本地案例库和公开网络证据；评分为策划可参考程度，不代表法律责任或权利归属判断。");
writeRows(scoreSheet, 4, [
  ["项目文件", "C:\\Users\\gaohy\\Desktop\\千问测试.pptx"],
  ["评估日期", AUDIT_DATE],
  ["总策划参考值", Number(totalScore)],
  ["总判断", "中等偏高策划参考值；优先重构洞察文案与活动机制，视觉设计需补充主视觉后复评。"],
  ["固定流程", "已执行：解析用户文件 + 本地搜索和网络搜索 + 分析产出报告；未执行：创意设计参考图 / PPT设计参考。"],
]);
scoreSheet.getRange("A4:A8").format.font.bold = true;
scoreSheet.getRange("A4:A8").format.fill.color = "#F4F7FB";
const moduleTable = writeRows(scoreSheet, 11, [["一级维度", "权重", "原始分", "加权分", "参考标签", "判断依据", "优化方向"], ...moduleRows]);
header(scoreSheet, 11, moduleTable.width);
colorLabels(scoreSheet, 12, 15, "E");
const internalTable = writeRows(scoreSheet, 18, [["一级维度", "内部维度", "内部权重", "分数", "判断依据", "动作"], ...internalRows]);
header(scoreSheet, 18, internalTable.width);
widths(scoreSheet, [18, 18, 10, 10, 54, 24, 36, 4, 4, 4, 4, 4, 4]);
scoreSheet.charts.add("bar", {
  title: "策划参考值四维评分",
  categories: moduleRows.map((row) => row[0]),
  series: [{ name: "原始分", values: moduleRows.map((row) => row[2]) }],
  from: { row: 4, col: 8 },
  extent: { widthPx: 520, heightPx: 300 },
  barOptions: { direction: "column", grouping: "clustered", gapWidth: 70 },
  dataLabels: { showValue: true, position: "outEnd" },
  hasLegend: false,
});
common(scoreSheet, "M");

const casesSheet = workbook.worksheets.add("可参考案例");
title(casesSheet, "可参考案例 - 本地与网络证据记录", "默认本地案例和公开网络资源按约 1:1 取证；同品牌/同公司案例不纳入评分，本次未识别到明确同品牌排除项。");
const caseTable = writeRows(casesSheet, 5, [["编号", "来源类型", "使用状态", "检索词", "案例名称/页面标题", "品牌/组织", "来源链接/本地ID", "来源域名/本地库", "可参考内容", "对应模块", "参考价值", "纳入评分", "排除/备注"], ...caseRows]);
header(casesSheet, 5, caseTable.width);
colorLabels(casesSheet, 6, 17, "K");
widths(casesSheet, [8, 10, 12, 34, 32, 18, 46, 20, 60, 24, 12, 10, 24]);
common(casesSheet, "M");

const suggestionsSheet = workbook.worksheets.add("创意修改建议");
title(suggestionsSheet, "创意修改建议 - 降低参考接近度并提升可执行性", "建议聚焦在可复用程度的转化，统一使用温和、可执行的优化口径。");
const suggestionTable = writeRows(suggestionsSheet, 5, [["模块", "当前问题", "修改方向", "具体执行动作", "示例表达", "优先级"], ...suggestionRows]);
header(suggestionsSheet, 5, suggestionTable.width);
widths(suggestionsSheet, [16, 44, 34, 52, 42, 10]);
for (let row = 6; row <= 12; row += 1) {
  const priority = suggestionsSheet.getRange(`F${row}`).values?.[0]?.[0] ?? "";
  suggestionsSheet.getRange(`F${row}`).format.fill.color = priority === "高" ? "#F8CBAD" : "#FFF2CC";
}
common(suggestionsSheet, "F");

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(OUTPUT_FILE);

const imported = await SpreadsheetFile.importXlsx(await FileBlob.load(OUTPUT_FILE));
const errors = await imported.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "formula error scan",
});

console.log(JSON.stringify({
  output: OUTPUT_FILE,
  totalScore,
  sheetCount: workbook.worksheets.length,
  formulaErrors: errors.ndjson,
}, null, 2));
