import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const root = "D:/目标无人机轨迹追踪_文献整理";
const outDir = path.join(root, "10_文献表格与写作材料");
const outPath = path.join(outDir, "多模态无人机3D跟踪_文献整理.xlsx");

const papers = [
  {
    id: 1,
    year: 2023,
    category: "背景综述",
    authors: "Yan et al.",
    title: "UAV Detection and Tracking in Urban Environments Using Passive Sensors: A Survey",
    modality: "RF + 声学 + 视觉 + 多传感器",
    task: "检测/定位/跟踪/系统综述",
    keyProblem: "单模态局限、多传感器必要性、城市复杂环境",
    teacherTopic: "为什么要多模态；任务必要性",
    contribution: "从被动传感器和系统部署角度说明多模态与边缘协同的必要性。",
    limitation: "更偏系统综述，对具体3D跟踪方法和模态缺失机制展开不深。",
    useInPaper: "背景综述；说明单模态不够以及多模态引入原因",
    priority: "高",
    path: "01_综述类文献_Survey/2023_Yan_UAV_Detection_Tracking_Urban_Environments_Passive_Sensors_Survey.pdf.pdf"
  },
  {
    id: 2,
    year: 2025,
    category: "背景综述",
    authors: "Yasmeen and Daescu",
    title: "Recent Research Progress on Ground-to-Air Vision-Based Anti-UAV Detection and Tracking Methodologies: A Review",
    modality: "RGB/IR 为主",
    task: "视觉检测/视觉跟踪综述",
    keyProblem: "小目标、远距离、复杂背景、实时性、遮挡",
    teacherTopic: "无人机目标难点；遮挡场景",
    contribution: "系统总结地面对空视觉检测与跟踪困难，适合说明无人机目标本身难点。",
    limitation: "主线是视觉，不是多模态3D跟踪。",
    useInPaper: "背景综述；说明无人机目标为什么难",
    priority: "高",
    path: "01_综述类文献_Survey/2025_Yasmeen_Ground_to_Air_Vision_Based_Anti_UAV_Detection_Tracking_Review.pdf.pdf"
  },
  {
    id: 3,
    year: 2020,
    category: "复杂场景跟踪",
    authors: "Wu et al.",
    title: "A Real-Time Robust Approach for Tracking UAVs in Infrared Videos",
    modality: "红外",
    task: "2D 跟踪",
    keyProblem: "红外小目标、实时性、复杂环境噪声",
    teacherTopic: "噪声场景；无人机目标难点",
    contribution: "说明在红外模态下，无人机小目标跟踪需要兼顾实时与鲁棒。",
    limitation: "不是3D任务，也没有直接处理模态缺失。",
    useInPaper: "复杂场景例证；补充单模态红外优势与局限",
    priority: "中",
    path: "04_视觉目标跟踪方法/2020_Wu_Real_Time_Robust_Tracking_UAVs_in_Infrared_Videos.pdf"
  },
  {
    id: 4,
    year: 2024,
    category: "状态估计/3D跟踪",
    authors: "Ye et al.",
    title: "Cauchy Kernel AEKF UAV Target Tracking Radar",
    modality: "雷达",
    task: "3D 状态估计/目标跟踪",
    keyProblem: "观测噪声、鲁棒滤波、状态补偿",
    teacherTopic: "噪声场景；为什么3D跟踪更难",
    contribution: "强调仅靠观测不够，3D跟踪需要显式滤波与状态补给。",
    limitation: "模态较单一，更偏传统滤波而非多模态深度融合。",
    useInPaper: "支撑状态补偿必要性；3D难点分析",
    priority: "高",
    path: "05_状态估计与轨迹预测/2024_Ye_Cauchy_Kernel_AEKF_UAV_Target_Tracking_Radar.pdf"
  },
  {
    id: 5,
    year: 2025,
    category: "状态估计/3D跟踪",
    authors: "Zhang et al.",
    title: "ESKF UAV Target Tracking Passive Measurements",
    modality: "被动测量",
    task: "3D 状态估计/目标跟踪",
    keyProblem: "被动观测不稳定、状态估计误差传播",
    teacherTopic: "为什么3D跟踪更难；任务必要性",
    contribution: "说明被动观测条件下三维状态估计难点及滤波补偿价值。",
    limitation: "不直接面向多模态缺失。",
    useInPaper: "支撑3D跟踪难点与状态补偿必要性",
    priority: "高",
    path: "05_状态估计与轨迹预测/2025_Zhang_ESKF_UAV_Target_Tracking_Passive_Measurements.pdf"
  },
  {
    id: 6,
    year: 2024,
    category: "模态缺失综述",
    authors: "Wu et al.",
    title: "Deep Multimodal Learning with Missing Modality: A Survey",
    modality: "多模态通用",
    task: "缺失模态学习综述",
    keyProblem: "模态缺失、模态失效、退化融合",
    teacherTopic: "单个模态失效/缺失/置信度",
    contribution: "直接给出缺失模态问题定义、方法范式和研究挑战。",
    limitation: "不是专门针对无人机任务。",
    useInPaper: "核心综述；直接对应老师主线",
    priority: "最高",
    path: "06_多模态融合/2024_Wu_Deep_Multimodal_Learning_with_Missing_Modality_Survey.pdf"
  },
  {
    id: 7,
    year: 2021,
    category: "多模态融合",
    authors: "Bultmann et al.",
    title: "Real-Time Multi-Modal Semantic Fusion on UAVs",
    modality: "多模态语义融合",
    task: "实时融合",
    keyProblem: "多源感知融合与实时部署",
    teacherTopic: "为什么要多模态；任务必要性",
    contribution: "从工程视角支撑多模态实时融合的必要性。",
    limitation: "更偏感知融合，不专门讨论反无人机3D跟踪。",
    useInPaper: "工程可行性和实时性支撑",
    priority: "中",
    path: "06_多模态融合/2021_Bultmann_Real_Time_Multi_Modal_Semantic_Fusion_on_UAVs.pdf"
  },
  {
    id: 8,
    year: 2020,
    category: "多模态融合+滤波",
    authors: "Lee et al.",
    title: "Multimodal Sensor Fusion with Differentiable Filters",
    modality: "多模态传感器",
    task: "融合 + 状态估计",
    keyProblem: "跨模态融合与状态推断联合建模",
    teacherTopic: "为什么3D跟踪更难；模态缺失/不稳定",
    contribution: "把多模态融合与滤波建模连起来，适合你的方法动机。",
    limitation: "不是无人机专用论文。",
    useInPaper: "方法思路启发；说明融合和状态补偿可以联合设计",
    priority: "高",
    path: "06_多模态融合/2020_Lee_Multimodal_Sensor_Fusion_with_Differentiable_Filters.pdf"
  },
  {
    id: 9,
    year: 2025,
    category: "遮挡鲁棒跟踪",
    authors: "Wu et al.",
    title: "ORTrack: Occlusion-Robust Vision Transformers for Real-Time UAV Tracking",
    modality: "视觉",
    task: "遮挡鲁棒跟踪",
    keyProblem: "遮挡恢复、实时跟踪、连续性",
    teacherTopic: "遮挡场景",
    contribution: "直接对应老师的遮挡问题，支撑‘遮挡后如何保持跟踪’。",
    limitation: "主体仍是视觉2D跟踪，不是多模态3D。",
    useInPaper: "遮挡问题章节的代表论文",
    priority: "高",
    path: "07_复杂场景问题/2025_Wu_ORTrack_Occlusion_Robust_Vision_Transformers_for_Real_Time_UAV_Tracking.pdf"
  },
  {
    id: 10,
    year: 2021,
    category: "可解释性",
    authors: "Joshi et al.",
    title: "A Review on Explainability in Multimodal Deep Neural Nets",
    modality: "多模态通用",
    task: "可解释性综述",
    keyProblem: "模型依赖信息不透明、融合机制难分析",
    teacherTopic: "可解释性",
    contribution: "为解释模型依赖哪个模态、为何失效提供理论入口。",
    limitation: "不是无人机方向专论。",
    useInPaper: "可解释性章节核心支撑",
    priority: "高",
    path: "08_我的方法相关/2021_Joshi_A_Review_on_Explainability_in_Multimodal_Deep_Neural_Nets.pdf"
  }
];

const problemMap = [
  ["研究问题", "核心含义", "对应论文", "可写结论"],
  ["噪声场景", "观测噪声会破坏检测稳定性与3D状态估计", "Wu 2020; Ye 2024; Zhang 2025", "噪声不仅影响单帧识别，还会沿状态更新传播，导致轨迹漂移。"],
  ["遮挡场景", "目标局部或整体不可见，连续跟踪和状态更新中断", "Yasmeen 2025; ORTrack 2025", "遮挡对无人机更致命，因为目标本来就小，遮挡后可用信息更少。"],
  ["模态失效/缺失/置信度下降", "某一模态完全缺失或质量下降，系统必须自适应降级", "Wu 2024; Lee 2020; Bultmann 2021", "多模态系统不能默认所有模态始终可用，鲁棒融合必须考虑不完整观测。"],
  ["可解释性", "需要知道模型依赖了哪个模态、为何失败", "Joshi 2021", "鲁棒性研究不能只看结果提升，还要能解释在失效场景下模型为何有效或无效。"]
];

const outline = [
  ["章节", "建议内容"],
  ["1. 引言", "低空空域管理背景；为什么要从检测走向多模态3D跟踪"],
  ["2. 研究必要性", "为什么要多模态；为什么任务必要"],
  ["3. 相关工作", "单模态检测/跟踪、多模态融合、3D跟踪与状态估计、模态缺失学习"],
  ["4. 关键挑战", "噪声、遮挡、模态缺失、可解释性"],
  ["5. 研究机会", "状态补给机制、自适应融合、模态置信度建模、可解释性分析"],
  ["6. 总结", "面向模态缺失场景的多模态无人机3D跟踪仍是未充分解决的问题"]
];

function setCellText(range, values) {
  range.values = values;
}

function styleHeader(range) {
  range.format.fill.color = "#1F4E79";
  range.format.font.color = "#FFFFFF";
  range.format.font.bold = true;
  range.format.horizontalAlignment = "center";
  range.format.verticalAlignment = "center";
  range.format.wrapText = true;
}

function addSheetFromMatrix(wb, name, matrix, opts = {}) {
  const sheet = wb.worksheets.add(name);
  const rowCount = matrix.length;
  const colCount = Math.max(...matrix.map(r => r.length));
  const endCol = String.fromCharCode("A".charCodeAt(0) + colCount - 1);
  const range = sheet.getRange(`A1:${endCol}${rowCount}`);
  setCellText(range, matrix);
  return sheet;
}

const workbook = Workbook.create();

const overview = workbook.worksheets.add("Overview");
setCellText(overview.getRange("A1:B8"), [
  ["项目", "内容"],
  ["主题", "面向模态缺失场景的多模态无人机三维跟踪鲁棒性研究"],
  ["论文数量", papers.length],
  ["核心主线", "多模态 + 3D 跟踪 + 模态缺失鲁棒性 + 可解释性"],
  ["四个问题", "噪声、遮挡、模态失效/缺失/置信度下降、可解释性"],
  ["最关键论文", "Wu 2024 Missing Modality Survey；Ye 2024；Zhang 2025；Yasmeen 2025；Yan 2023"],
  ["写作建议", "先交代多模态必要性，再分析3D难点，再展开四个问题"],
  ["当前状态", "已完成第一轮文献收集与课程论文初稿整理"]
]);
styleHeader(overview.getRange("A1:B1"));
overview.getRange("A1:B8").format.wrapText = true;
overview.getRange("A1:B8").format.verticalAlignment = "top";
overview.getRange("A:A").format.columnWidthPx = 140;
overview.getRange("B:B").format.columnWidthPx = 620;

const masterRows = [
  ["序号", "年份", "类别", "作者", "题目", "模态", "任务", "核心问题", "对应老师要求", "主要贡献", "主要局限", "在正文中的作用", "优先级", "文件路径"]
];
for (const p of papers) {
  masterRows.push([
    p.id, p.year, p.category, p.authors, p.title, p.modality, p.task, p.keyProblem,
    p.teacherTopic, p.contribution, p.limitation, p.useInPaper, p.priority, p.path
  ]);
}
const master = addSheetFromMatrix(workbook, "Literature_Master", masterRows);
styleHeader(master.getRange("A1:N1"));
master.getRange(`A2:N${masterRows.length}`).format.wrapText = true;
master.getRange(`A2:N${masterRows.length}`).format.verticalAlignment = "top";
const masterWidths = [55, 65, 110, 120, 340, 140, 140, 180, 170, 240, 220, 220, 70, 260];
masterWidths.forEach((w, i) => {
  const col = String.fromCharCode("A".charCodeAt(0) + i);
  master.getRange(`${col}:${col}`).format.columnWidthPx = w;
});

const problem = addSheetFromMatrix(workbook, "Problem_Map", problemMap);
styleHeader(problem.getRange("A1:D1"));
problem.getRange("A2:D5").format.wrapText = true;
problem.getRange("A2:D5").format.verticalAlignment = "top";
[140, 260, 240, 360].forEach((w, i) => {
  const col = String.fromCharCode("A".charCodeAt(0) + i);
  problem.getRange(`${col}:${col}`).format.columnWidthPx = w;
});

const draft = addSheetFromMatrix(workbook, "Paper_Outline", outline);
styleHeader(draft.getRange("A1:B1"));
draft.getRange("A2:B7").format.wrapText = true;
draft.getRange("A2:B7").format.verticalAlignment = "top";
[120, 620].forEach((w, i) => {
  const col = String.fromCharCode("A".charCodeAt(0) + i);
  draft.getRange(`${col}:${col}`).format.columnWidthPx = w;
});

const readingRows = [
  ["顺序", "论文", "为什么先看", "建议输出"],
  [1, "Yasmeen 2025", "先理解无人机视觉目标难点和检测/跟踪关系", "写出‘无人机为什么难’的 5 句话"],
  [2, "Yan 2023", "建立多模态与系统视角", "写出‘为什么要多模态’的段落"],
  [3, "Wu 2024 Missing Modality Survey", "进入老师主线", "写出模态缺失/失效/置信度下降定义"],
  [4, "Ye 2024", "理解滤波与状态补偿", "写出为什么3D跟踪需要状态估计"],
  [5, "Zhang 2025", "补足被动观测三维状态估计", "写出3D跟踪难点段落"],
  [6, "ORTrack 2025", "补遮挡场景", "写出遮挡问题段落"],
  [7, "Joshi 2021", "补可解释性", "写出可解释性问题段落"]
];
const reading = addSheetFromMatrix(workbook, "Reading_Plan", readingRows);
styleHeader(reading.getRange("A1:D1"));
reading.getRange("A2:D8").format.wrapText = true;
reading.getRange("A2:D8").format.verticalAlignment = "top";
[60, 220, 320, 280].forEach((w, i) => {
  const col = String.fromCharCode("A".charCodeAt(0) + i);
  reading.getRange(`${col}:${col}`).format.columnWidthPx = w;
});

await fs.mkdir(outDir, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outPath);
console.log(outPath);
