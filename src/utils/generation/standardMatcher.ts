/**
 * @fileoverview 绩效质量标准库智能预处理与岗位/任务匹配引擎。
 * 负责：
 * 1. 精准判断岗位是否属于开发/研发类岗位（支持 GIS 等，避免误伤测试/运维工程师）；
 * 2. 为质量标准库分配唯一 ID（STD-01...）并对重名分类（如多版本“功能测试”）自动消歧；
 * 3. 基于岗位亲和度与中文关键词/双字切分相似度，为每条用户输入工作内容预匹配最相关的候选标准。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

import { cleanLeadingIndex, type QualityStandardItem } from "../excelHelper";
import type {
  AnnotatedQualityStandard,
  LastMonthQualityStyleSample,
  StandardMatchCandidate,
  WorkLineStandardHint,
} from "./types";

/** 明确属于非研发岗位的排除关键词（除非岗位名同时明确包含“开发”或“研发”） */
const NON_DEV_EXCLUSION_RE = /测试|质检|QA|运维|实施|算法|售前|售后|产品|设计|UI|UX|行政|人事|HR|财务|会计|出纳|销售|商务|市场|客服|运营|文员|法务/i;

/** 明确属于开发/研发类岗位的核心关键词 */
const DEV_CORE_POSITION_RE = /开发|研发|前端|后端|全栈|架构|程序员|软件|GIS|APP|安卓|Android|iOS|鸿蒙|Harmony|嵌入式|小程序|Web|Java|Python|Go|C\+\+|Vue|React|Node|dev|engineer/i;

/**
 * 智能判断给定岗位名称是否属于开发/研发类岗位。
 * 修复历史上仅匹配“工程师”导致“测试工程师 / 运维工程师 / 实施工程师”被误判并强加“市场侧临时新增开发任务”的缺陷。
 *
 * @param position 员工岗位名称
 * @returns 是否属于开发/研发类岗位
 */
export function isDevPositionByTitle(position: string): boolean {
  const normalized = (position || "").trim();
  if (!normalized) return false;

  // 若岗位明确带“开发”或“研发”（如“测试开发工程师”、“运维开发工程师”），直接认定为开发岗
  if (/开发|研发/.test(normalized)) {
    return true;
  }

  // 若属于纯测试、运维、产品、实施、行政等非研发岗，直接排除
  if (NON_DEV_EXCLUSION_RE.test(normalized)) {
    return false;
  }

  // 其余情况校验是否命中典型研发技术岗关键字（不再泛匹配单独的“工程师”）
  return DEV_CORE_POSITION_RE.test(normalized);
}

/**
 * 统计分条文本中的编号条款数（如 1. / 2. / 3. / 4. 或换行条目数）。
 *
 * @param text 质量目标或质量标准文本
 * @returns 识别到的顶层条款数目
 */
export function countStandardClauses(text: string): number {
  if (!text || !text.trim()) return 0;
  // 匹配顶层数字序号开头行（排除子序号如 "1)."）
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0);
  const topNumbered = lines.filter((line) => /^\d+\s*[.、．](?!\))/.test(line));
  if (topNumbered.length > 0) {
    return topNumbered.length;
  }
  return lines.length;
}

/**
 * 对原始质量标准库列表进行唯一编号与重名分类消歧标注。
 * 例如存在两条同名“功能测试”时，会自动标注为“功能测试（3条细则版）”与“功能测试（4条细则版）”。
 *
 * @param standards 原始质量标准库列表
 * @returns 增强后的标准库列表
 */
export function annotateStandards(standards: QualityStandardItem[]): AnnotatedQualityStandard[] {
  const nameCounts = new Map<string, number>();
  for (const item of standards) {
    const key = item.categoryType.trim();
    nameCounts.set(key, (nameCounts.get(key) || 0) + 1);
  }

  const seenPerName = new Map<string, number>();
  return standards.map((item, idx) => {
    const id = `STD-${String(idx + 1).padStart(2, "0")}`;
    const baseName = item.categoryType.trim();
    const targetClauseCount = countStandardClauses(item.qualityTarget);
    const standardClauseCount = countStandardClauses(item.qualityStandard);

    let displayName = baseName;
    if ((nameCounts.get(baseName) || 0) > 1) {
      const seq = (seenPerName.get(baseName) || 0) + 1;
      seenPerName.set(baseName, seq);
      displayName = `${baseName}（版本${seq}：${targetClauseCount}项目标/${standardClauseCount}项标准）`;
    }

    return {
      ...item,
      id,
      displayName,
      targetClauseCount,
      standardClauseCount,
    };
  });
}

/**
 * 将中文与英文短语提取为用于轻量本地检索的语义特征集合（关键词 + 中文双字 N-gram）。
 *
 * @param text 输入文本
 * @returns 特征词集合
 */
function extractSemanticTokens(text: string): Set<string> {
  const normalized = (text || "").toLowerCase().replace(/[^\u4e00-\u9fa5a-z0-9]+/g, " ").trim();
  const tokens = new Set<string>();
  if (!normalized) return tokens;

  const segments = normalized.split(/\s+/);
  for (const seg of segments) {
    if (!seg) continue;
    if (/^[a-z0-9]+$/.test(seg)) {
      if (seg.length >= 2) tokens.add(seg);
      continue;
    }
    // 中文片段按双字（Bigram）切片，兼顾“功能开发”“线上问题”“无人机”“数据清洗”等常见业务词
    if (seg.length <= 2) {
      tokens.add(seg);
    } else {
      for (let i = 0; i < seg.length - 1; i++) {
        tokens.add(seg.slice(i, i + 2));
      }
    }
  }
  return tokens;
}

/** 质量目标/扣分细则正文中的通用高频套话停用词（过滤后仅保留具备强区分度的业务特征词，杜绝误匹配） */
const BOILERPLATE_STOP_TOKENS = new Set([
  "满意", "意度", "投诉", "扣分", "标准", "详见", "客户", "业务", "部门", "衡量",
  "不得", "得分", "要求", "完成", "工作", "原有", "正常", "运行", "影响", "进行",
  "按照", "依照", "严格", "达到", "累计", "以上", "以下", "低于", "高于", "降低",
  "每降", "每遗", "遗漏", "一个", "一次", "每次", "每处", "每个", "问题", "处理",
  "相关", "过程", "造成", "阻碍", "交付", "质量", "目标", "及时", "解决", "修复",
  "规定", "时效", "等级", "定义", "未按", "出现", "发生", "内部", "外部", "公司",
  "人员", "同事", "配合", "协助", "功能", "系统", "内容", "文档", "数据", "错误",
  "准确", "完整", "规范", "情况", "记录", "填写", "有效", "提出", "指派", "截止",
]);

/** 业务动作/场景关键词到标准库分类的领域加权规则（扩大覆盖范围以尽量提高质量标准库命中率） */
const DOMAIN_AFFINITY_RULES: Array<{ label: string; lineRe: RegExp; categoryRe: RegExp; bonus: number }> = [
  { label: "线上问题与缺陷处置", lineRe: /线上问题|问题处理|客诉|排障|运维反馈|售后问题|缺陷整改|bug修复|bug整改|bug|值班|轮值|故障排查|异常处置/i, categoryRe: /线上问题处理|维护/, bonus: 5 },
  { label: "功能测试与回归验证", lineRe: /测试|回归|用例|禅道|提测|验收测试|质检|冒烟/i, categoryRe: /测试/, bonus: 5.5 },
  { label: "功能优化与性能重构", lineRe: /优化|重构|性能|体验提升|改造|升级|调优|适配|交互改进|提速/i, categoryRe: /功能优化|优化/, bonus: 5 },
  { label: "功能开发与模块交付", lineRe: /开发|新增|功能|模块|页面|接口|对接|联调|实现|搭建|迭代|版本开发|大屏|看板|小程序|APP|端开发|原型/i, categoryRe: /功能开发/, bonus: 5.5 },
  { label: "无人机业务专项", lineRe: /无人机|航线|推拉流|飞控|识别模型|图传|巡检/i, categoryRe: /无人机/, bonus: 4.5 },
  { label: "数据清洗与治理", lineRe: /清洗|治理|ETL|数据核对|数据迁移|数据整理|数据导入|数据校对/i, categoryRe: /数据清洗/, bonus: 5.5 },
  { label: "技术方案与架构设计", lineRe: /方案|架构设计|技术调研|评审文档|设计文档|选型|可行性分析|技术规划/i, categoryRe: /技术方案/, bonus: 5.5 },
  { label: "技术分享与培训宣讲", lineRe: /分享|培训|宣讲|授课|指导|带教/i, categoryRe: /技术分享|培训/, bonus: 5 },
  { label: "代码审查与走查归档", lineRe: /代码审查|code\s*review|走查|审计|CR\b|NAS/i, categoryRe: /代码审查/, bonus: 5.5 },
  { label: "平台部署与环境维护", lineRe: /部署|上线|发布|容器|显卡|昇腾|英伟达|运维|环境搭建|服务维护/i, categoryRe: /部署|维护/, bonus: 4.5 },
  { label: "智慧燃气与财务业务", lineRe: /营业厅|民和|合浦|叙永|缴费|财务|充值/i, categoryRe: /智慧燃气|线上问题处理/, bonus: 3.5 },
];

/** 判断工作行是否包含“线上问题/缺陷排查/客诉运维”语义意图 */
const ISSUE_HANDLING_INTENT_RE = /线上|问题|bug|缺陷|排查|客诉|故障|反馈|整改|修复|值班|轮值|台账|营业厅|售后|排障/i;

/**
 * 提取标准库指标正文（质量目标 + 质量标准扣分细则）中具备强区分度的业务特征词（剔除通用套话）。
 *
 * @param standard 增强标准库条目
 * @returns 高区分度正文特征词集合
 */
function extractDistinctiveBodyTokens(standard: AnnotatedQualityStandard): Set<string> {
  const rawTokens = extractSemanticTokens(`${standard.qualityTarget} ${standard.qualityStandard}`);
  const distinctive = new Set<string>();
  for (const tk of rawTokens) {
    if (tk.length < 2) continue;
    if (/^\d+$/.test(tk)) continue;
    if (BOILERPLATE_STOP_TOKENS.has(tk)) continue;
    distinctive.add(tk);
  }
  return distinctive;
}

/**
 * 计算单条解释说明与某条标准库项之间的全字段（分类 + 指标正文 + 扣分细则 + 领域意图 + 岗位亲和）联合匹配分值与可读命中原因。
 *
 * @param workLine 清洗后的工作内容（解释说明）
 * @param position 员工岗位名称
 * @param standard 增强标准库条目
 * @returns 包含综合得分与可读命中原因的结果对象
 */
function scoreStandardMatchDetailed(
  workLine: string,
  position: string,
  standard: AnnotatedQualityStandard,
): { score: number; reasons: string[] } {
  const cat = standard.categoryType;
  // 排除“市场侧临时新增开发任务”参与常规行抢占（除非用户明确写了“市场侧”）
  if (cat.includes("市场侧") && !workLine.includes("市场侧")) {
    return { score: -10, reasons: [] };
  }

  let score = 0;
  const reasons: string[] = [];
  const lineTokens = extractSemanticTokens(workLine);
  const catTokens = extractSemanticTokens(cat);

  // 1. 分类名称直接命中或子词重叠得分
  if (workLine.toLowerCase().includes(cat.toLowerCase())) {
    score += 8;
    reasons.push(`分类直命中「${cat}」`);
  } else {
    const hitCatTokens: string[] = [];
    for (const token of catTokens) {
      if (lineTokens.has(token)) {
        score += 2.2;
        hitCatTokens.push(token);
      }
    }
    if (hitCatTokens.length > 0) {
      reasons.push(`分类词命中：${hitCatTokens.slice(0, 3).join("/")}`);
    }
  }

  // 2. 指标正文与扣分细则（qualityTarget + qualityStandard）特征词深度匹配
  //    解决“解释说明中提到禅道/NAS/昇腾/英伟达/财务缴费/台账/知识库/大模型等具体指标词，但分类名较简短”的匹配盲区，
  //    同时也让用户上传的任意自定义标准库都能按正文指标与扣分项精准命中！
  const bodyTokens = extractDistinctiveBodyTokens(standard);
  const hitBodyTokens: string[] = [];
  for (const token of bodyTokens) {
    if (lineTokens.has(token)) {
      hitBodyTokens.push(token);
    }
  }
  if (hitBodyTokens.length > 0) {
    // 单条标准最多累计 6 分正文加权，避免超长标准条目过度支配排序
    const bodyBonus = Math.min(6, hitBodyTokens.length * 1.4);
    score += bodyBonus;
    reasons.push(`指标/扣分正文命中：${hitBodyTokens.slice(0, 3).join("/")}`);
  }

  // 3. 领域动作关键词加权
  for (const rule of DOMAIN_AFFINITY_RULES) {
    if (rule.lineRe.test(workLine) && rule.categoryRe.test(cat)) {
      score += rule.bonus;
      reasons.push(`业务意图：${rule.label}`);
    }
  }

  // 3.1 动作意图纠偏：若标准属于“线上问题处理”，但工作内容无任何缺陷/排障/客诉意图（如纯“智慧燃气大屏新增开发”），降低误抢占分值
  if (cat.includes("线上问题处理") && !ISSUE_HANDLING_INTENT_RE.test(workLine)) {
    score -= 6;
  }

  // 4. 岗位亲和度微调（仅在任务内容本身已与该标准存在语义相关 score > 0 时生效，防止无关任务仅因岗位名被误匹配）
  if (score > 0) {
    const pos = position || "";
    if (/前端|APP|安卓|Android|iOS|鸿蒙|小程序|Web|Vue|React/i.test(pos)) {
      if (cat.includes("前端")) {
        score += 3;
        reasons.push("岗位亲和（前端/移动端）");
      }
      if (cat.includes("后端")) score -= 3;
      if (cat.includes("测试") && !/测试/.test(workLine)) score -= 2;
    } else if (/后端|服务端|Java|Python|Go|接口|数据库|算法/i.test(pos)) {
      if (cat.includes("后端")) {
        score += 3;
        reasons.push("岗位亲和（后端/服务端）");
      }
      if (cat.includes("前端")) score -= 3;
      if (cat.includes("测试") && !/测试/.test(workLine)) score -= 2;
    } else if (/测试|QA|质检/i.test(pos)) {
      if (cat.includes("测试")) {
        score += 3.5;
        reasons.push("岗位亲和（测试/QA）");
      }
      if (cat.includes("开发")) score -= 2.5;
    }

    // 5. 对于存在双版本的“功能测试”，优先推荐 4 条更细化量化版本
    if (cat === "功能测试" && standard.targetClauseCount >= 4) {
      score += 0.5;
    }
  }

  return { score: Math.round(score * 10) / 10, reasons };
}

/**
 * 解析并清洗用户输入的本月工作内容有效行（过滤空白行，剥离冗余前缀序号）。
 *
 * @param rawWorkContent 用户输入的原始本月工作内容文本
 * @returns 清洗后的非空工作行数组
 */
export function parseWorkInputLines(rawWorkContent: string): string[] {
  return (rawWorkContent || "")
    .split(/\r?\n/)
    .map((line) => cleanLeadingIndex(line.trim()))
    .filter((line) => line.length > 0);
}

/** 单条上月质量样例最大保留字数，防范外部粘贴超长文本占用上下文或注入攻击 */
const MAX_LAST_MONTH_SAMPLE_CHARS = 400;

/**
 * 从上月绩效回顾文本中自动提炼结构化的“质量目标 + 质量标准”写法风格范本。
 * 兼容系统自动导入 Excel 生成的 `【任务 N】` 格式以及用户手工粘贴的自由文本。
 *
 * @param lastMonthPerformance 上月绩效回顾原文
 * @returns 提炼出的风格范本列表（最多保留 6 条有效且不重复的范本）
 */
export function extractLastMonthStyleSamples(lastMonthPerformance: string): LastMonthQualityStyleSample[] {
  const raw = (lastMonthPerformance || "").trim();
  if (!raw) return [];

  const samples: LastMonthQualityStyleSample[] = [];
  const seenKeys = new Set<string>();

  // 1. 优先解析标准导入格式：按【任务 N】分块提取
  const blocks = raw.split(/【任务\s*\d+】/).slice(1);
  for (const block of blocks) {
    const catMatch = block.match(/板块[:：]\s*([^\n\r]+)/);
    const descMatch = block.match(/-\s*任务描述[:：]\s*([\s\S]*?)(?=\n-\s*(?:时间目标|数量目标|质量目标)[:：]|$)/);
    const targetMatch = block.match(/-\s*质量目标[:：]\s*([\s\S]*?)(?=\n-\s*(?:时间标准|数量标准|质量标准)[:：]|$)/);
    const stdMatch = block.match(/-\s*质量标准[:：]\s*([\s\S]*?)(?=\n【任务|\n\n【|$)/);

    const qualityTarget = (targetMatch?.[1] || "").trim().slice(0, MAX_LAST_MONTH_SAMPLE_CHARS);
    const qualityStandard = (stdMatch?.[1] || "").trim().slice(0, MAX_LAST_MONTH_SAMPLE_CHARS);
    if (!qualityTarget && !qualityStandard) continue;

    const dedupKey = `${qualityTarget.slice(0, 60)}||${qualityStandard.slice(0, 60)}`;
    if (seenKeys.has(dedupKey)) continue;
    seenKeys.add(dedupKey);

    samples.push({
      category: (catMatch?.[1] || "历史任务").trim().slice(0, 40),
      description: (descMatch?.[1] || "").trim().slice(0, 120),
      qualityTarget,
      qualityStandard,
    });

    if (samples.length >= 6) break;
  }

  // 2. 兜底解析手工粘贴文本（包含“质量目标”与“质量标准”关键词对）
  if (samples.length === 0 && /质量目标/.test(raw) && /质量标准/.test(raw)) {
    const targetMatches = [...raw.matchAll(/质量目标[:：]\s*([\s\S]*?)(?=时间标准|数量标准|质量标准|$)/g)];
    const stdMatches = [...raw.matchAll(/质量标准[:：]\s*([\s\S]*?)(?=【任务|任务描述|质量目标|$)/g)];
    const pairCount = Math.min(targetMatches.length, stdMatches.length, 4);
    for (let i = 0; i < pairCount; i++) {
      const qualityTarget = (targetMatches[i][1] || "").trim().slice(0, MAX_LAST_MONTH_SAMPLE_CHARS);
      const qualityStandard = (stdMatches[i][1] || "").trim().slice(0, MAX_LAST_MONTH_SAMPLE_CHARS);
      if (qualityTarget || qualityStandard) {
        samples.push({
          category: `上月参考风格 ${i + 1}`,
          description: "",
          qualityTarget,
          qualityStandard,
        });
      }
    }
  }

  return samples;
}

/**
 * 在上月绩效风格范本中为某条工作内容查找最相关的历史写法参考。
 *
 * @param workLine 当前工作内容
 * @param lastMonthSamples 已提炼的上月范本列表
 * @returns 最相似的上月范本（若无明显语义相似则返回首条范本作为通用风格参考）
 */
function findClosestLastMonthSample(
  workLine: string,
  lastMonthSamples: LastMonthQualityStyleSample[],
): LastMonthQualityStyleSample | undefined {
  if (lastMonthSamples.length === 0) return undefined;

  const lineTokens = extractSemanticTokens(workLine);
  let bestSample = lastMonthSamples[0];
  let bestOverlap = -1;

  for (const sample of lastMonthSamples) {
    const sampleTokens = extractSemanticTokens(`${sample.category} ${sample.description}`);
    let overlap = 0;
    for (const tk of lineTokens) {
      if (sampleTokens.has(tk)) overlap++;
    }
    if (overlap > bestOverlap) {
      bestOverlap = overlap;
      bestSample = sample;
    }
  }

  return bestSample;
}

/**
 * 按单条解释说明对全部质量标准库进行全字段相关性打分并排序（用于输入预分析与表格单行智能推荐）。
 *
 * @param description 任务解释说明（可拼接板块名）
 * @param position 员工岗位名称
 * @param annotatedStandards 已编号消歧的标准库列表
 * @param minScore 最低入选分值阈值（传 -Infinity 可返回全量排序列表）
 * @param topK 返回条数上限
 * @returns 带置信度与命中理由的候选标准数组
 */
export function rankStandardsForDescription(
  description: string,
  position: string,
  annotatedStandards: AnnotatedQualityStandard[],
  minScore = 2.5,
  topK = 3,
): StandardMatchCandidate[] {
  if (annotatedStandards.length === 0 || !description.trim()) {
    return [];
  }

  return annotatedStandards
    .map((standard) => {
      const { score, reasons } = scoreStandardMatchDetailed(description, position, standard);
      const confidence: "high" | "medium" = score >= 6.5 ? "high" : "medium";
      return {
        standard,
        score,
        confidence,
        matchedReasons: reasons,
      };
    })
    .filter((item) => item.score >= minScore)
    .sort((a, b) => b.score - a.score)
    .slice(0, topK);
}

/**
 * 为用户的每一行工作内容（解释说明）执行全字段预匹配，返回最相关的候选标准库指标/扣分项及用户显式锁定项；
 * 当标准库未出现高置信度匹配且存在上月绩效时，自动附带最贴近的上月质量写法风格参考。
 *
 * @param workLines 清洗后的工作内容行数组
 * @param position 员工岗位名称
 * @param annotatedStandards 已编号消歧的标准库列表
 * @param lastMonthSamples 可选的上月绩效质量风格范本列表
 * @param pinnedStandards 可选的用户按行手动锁定标准映射（1-based lineIndex -> standard.id 或 "__none__"）
 * @returns 每行对应的完整预匹配分析结果
 */
export function matchWorkLinesToStandards(
  workLines: string[],
  position: string,
  annotatedStandards: AnnotatedQualityStandard[],
  lastMonthSamples: LastMonthQualityStyleSample[] = [],
  pinnedStandards?: Record<number, string>,
): WorkLineStandardHint[] {
  const stdById = new Map(annotatedStandards.map((s) => [s.id, s]));

  return workLines.map((line, idx) => {
    const lineIndex = idx + 1;
    const pinnedValue = pinnedStandards?.[lineIndex];
    const forceSkipStandard = pinnedValue === "__none__";
    const pinnedStandard = pinnedValue && !forceSkipStandard ? stdById.get(pinnedValue) : undefined;

    const rankedMatches = forceSkipStandard
      ? []
      : rankStandardsForDescription(line, position, annotatedStandards, 2.5, 3);

    const candidates = pinnedStandard
      ? [pinnedStandard]
      : rankedMatches.slice(0, 2).map((m) => m.standard);

    const lastMonthReference =
      !pinnedStandard && (forceSkipStandard || candidates.length === 0) && lastMonthSamples.length > 0
        ? findClosestLastMonthSample(line, lastMonthSamples)
        : undefined;

    return {
      lineIndex,
      cleanedLine: line,
      candidates,
      rankedMatches,
      pinnedStandard,
      forceSkipStandard,
      lastMonthReference,
    };
  });
}

/**
 * 为单条任务（局部润色场景）查找最相关的 Top-K 标准库条目。
 *
 * @param description 任务描述与板块拼接文本
 * @param position 员工岗位
 * @param annotatedStandards 已编号消歧的标准库列表
 * @param topK 返回最大条数，默认 5
 * @returns 相关度最高 Standard 列表
 */
export function matchTopStandardsForSingleTask(
  description: string,
  position: string,
  annotatedStandards: AnnotatedQualityStandard[],
  topK = 5,
): AnnotatedQualityStandard[] {
  return rankStandardsForDescription(description, position, annotatedStandards, -Infinity, topK).map(
    (item) => item.standard,
  );
}

/**
 * 将匹配到的标准库“质量目标”与“质量标准扣分细则”安全参数化适配到当前任务与考核月份：
 * 1. 自动替换标准库范例中的历史日期（如 8月27日 / 截止30日）；
 * 2. 若标准库包含 “XX” 占位符，从当前任务解释说明中安全提取简短主题词（≤24字）进行替换。
 *
 * @param standard 命中的标准库条目
 * @param taskDescription 当前任务解释说明
 * @param targetMonth 考核月份（YYYY-MM）
 * @returns 参数化适配后的质量目标与质量标准扣分细则
 */
export function adaptStandardClausesForTask(
  standard: QualityStandardItem,
  taskDescription: string,
  targetMonth: string,
): { qualityTarget: string; qualityStandard: string } {
  const now = new Date();
  let year = now.getFullYear();
  let month = now.getMonth() + 1;
  let lastDay = new Date(year, month, 0).getDate();
  if (targetMonth && typeof targetMonth === "string") {
    const parts = targetMonth.split("-");
    if (parts.length === 2) {
      const py = parseInt(parts[0], 10);
      const pm = parseInt(parts[1], 10);
      if (!isNaN(py) && !isNaN(pm) && pm >= 1 && pm <= 12) {
        year = py;
        month = pm;
        lastDay = new Date(year, month, 0).getDate();
      }
    }
  }
  const bugCutoffDay = Math.max(25, lastDay - 3);

  // 从解释说明提取简短安全的业务主题短语用于替换 "XX" 占位符
  const safeSubject = cleanLeadingIndex(taskDescription || "")
    .split(/[：:，,。；;\n]/)[0]
    .replace(/完成|负责|开展|进行/g, "")
    .trim()
    .slice(0, 24);

  const adapt = (raw: string): string => {
    let out = (raw || "").replace(/\\r\\n/g, "\n").replace(/\\n/g, "\n").replace(/\r\n/g, "\n").trim();
    out = out.replace(/8月27日/g, `${month}月${bugCutoffDay}日`);
    out = out.replace(/截止30日/g, `截止${month}月${lastDay}日`);
    if (safeSubject) {
      out = out.replace(/XX/gi, safeSubject);
    }
    return out;
  };

  return {
    qualityTarget: adapt(standard.qualityTarget),
    qualityStandard: adapt(standard.qualityStandard),
  };
}
