/**
 * @fileoverview 正式员工绩效任务确定性规范化与数学完备权重配平引擎。
 * 职责：
 * 1. 修复模型输出中常见的字面量 `\\n`、前缀序号、不合规日期占位符及空字段；
 * 2. 严格同步等级与类型（核心/重要 -> KPI，常规/辅助 -> CPI）；
 * 3. 采用 5% 整数单元（共 20 个单元 = 100%）实现数学完备、零浮点误差、无越界冲突的权重配平算法；
 * 4. 在启用市场侧扣分项策略时确保精准存在且不重复。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

import { cleanLeadingIndex, type PerformanceTask, type QualityStandardItem } from "../excelHelper";
import { parseTargetMonthParts } from "./promptBuilder";
import {
  adaptStandardClausesForTask,
  annotateStandards,
  countStandardClauses,
  rankStandardsForDescription,
} from "./standardMatcher";
import type { AnnotatedQualityStandard } from "./types";

/** 合法的任务等级白名单 */
const VALID_LEVELS = ["核心战略任务", "重要关键任务", "常规执行任务", "辅助零散任务"] as const;

/**
 * 判断某项任务是否属于“扣分项”任务（不参与 100% 常规权重配平）。
 *
 * @param task 单项绩效任务
 * @returns 是否为扣分项
 */
export function isDeductionTask(task: PerformanceTask): boolean {
  return (
    task.weight === "扣分项" ||
    (typeof task.weight === "string" && task.weight.includes("扣分")) ||
    task.category === "市场侧临时新增开发任务" ||
    Boolean(task.description && task.description.includes("市场侧临时新增"))
  );
}

/**
 * 规范化多行分条文本（质量目标、质量标准）：
 * 1. 修复模型二次转义输出的字面量 `\\n` 为真实换行符 `\n`；
 * 2. 若多个编号条款被挤在同一行（如 `1.xxx；2.xxx`），自动在非首条序号前补充换行；
 * 3. 清理多余空白行与首尾空格。
 *
 * @param raw 原始多行文本
 * @returns 排版整洁的规范化多行文本
 */
export function normalizeMultilineClauses(raw: string | undefined): string {
  if (!raw) return "";
  let text = String(raw)
    // 修复字面量 "\n"（两个字符）为真实换行符
    .replace(/\\r\\n/g, "\n")
    .replace(/\\n/g, "\n")
    .replace(/\r\n/g, "\n")
    .trim();

  // 若整段文本无换行但包含 "2." / "3." / "4." 等中文标点后紧跟序号，拆分为独立行（避免误拆小数如 99.9 或版本号 V2.1）
  if (!text.includes("\n") && /[；;。]\s*[2-9][.、．]/.test(text)) {
    text = text.replace(/([；;。])\s*([2-9][.、．])/g, "$1\n$2");
  }

  return text
    .split("\n")
    .map((line) => line.trim())
    .filter((line) => line.length > 0)
    .join("\n");
}

/**
 * 根据任务等级返回其强制绑定的指标类型（核心/重要 -> KPI；常规/辅助 -> CPI）。
 *
 * @param level 任务等级
 * @returns 对应的指标类型
 */
export function resolveTypeByLevel(level: string): "KPI" | "CPI" {
  return level === "核心战略任务" || level === "重要关键任务" ? "KPI" : "CPI";
}

/**
 * 计算常规考核任务（排除扣分项）的权重总和。
 *
 * @param tasks 任务列表
 * @returns 权重总和（如 1.0 表示 100%）
 */
export function getNormalTasksTotalWeight(tasks: PerformanceTask[]): number {
  const total = tasks
    .filter((t) => !isDeductionTask(t))
    .reduce((sum, t) => {
      const val = parseNumericWeight(t.weight);
      return sum + (val ?? 0);
    }, 0);
  return Math.round(total * 1000) / 1000;
}

/**
 * 将权重字段安全解析为 0~1 小数数值；若无法解析或为扣分项则返回 null。
 *
 * @param weight 原始权重值（如 0.25、"0.25"、"25%"、"扣分项"）
 * @returns 解析后的小数权重或 null
 */
export function parseNumericWeight(weight: number | string | undefined): number | null {
  if (typeof weight === "number" && !isNaN(weight) && isFinite(weight)) {
    return weight > 1 ? weight / 100 : weight;
  }
  if (typeof weight === "string") {
    const clean = weight.trim();
    if (!clean || clean.includes("扣分")) return null;
    const numeric = parseFloat(clean.replace("%", ""));
    if (isNaN(numeric) || !isFinite(numeric)) return null;
    return numeric > 1 || clean.includes("%") ? numeric / 100 : numeric;
  }
  return null;
}

/**
 * 数学完备的权重配平算法（基于 5% 整数单元，20 单元 = 100%）。
 * 保证输出 100% 满足全部 5 项企业考核合规红线：
 * 1. 常规任务总权重严格等于 1.00 (100%)，零浮点误差；
 * 2. 单项权重为 5% 的倍数，最小 5% (0.05)、最大 30% (0.30)；
 * 3. 核心战略任务 / 重要关键任务 (KPI) 权重位于 [20%, 30%]；
 * 4. 常规执行任务 / 辅助零散任务 (CPI) 权重位于 [5%, 20%]；
 * 5. 当高优 KPI 数量过多导致下限和 > 100% 时，自动将权重最低的超额 KPI 降级为常规执行任务 (CPI)；
 *    当 4 项全为 CPI 导致上限和 < 100% 时，自动将权重最高的 CPI 升级为重要关键任务 (KPI)。
 *
 * @param tasks 待配平的任务数组（原地更新并返回新引用）
 * @returns 配平后的任务数组
 */
export function rebalanceTaskWeights(tasks: PerformanceTask[]): PerformanceTask[] {
  const normalTasks = tasks.filter((t) => !isDeductionTask(t));
  if (normalTasks.length === 0) {
    return tasks;
  }

  // 1. 规范化每个常规任务的等级、类型和初始 5% 整数单元（1 单元 = 0.05）
  interface UnitEntry {
    task: PerformanceTask;
    units: number;
    originalIndex: number;
  }

  const entries: UnitEntry[] = normalTasks.map((task, idx) => {
    if (!VALID_LEVELS.includes(task.level as (typeof VALID_LEVELS)[number])) {
      task.level = "常规执行任务";
    }
    task.type = resolveTypeByLevel(task.level);

    const parsed = parseNumericWeight(task.weight);
    const rawUnits = parsed !== null ? Math.round(parsed * 20) : task.type === "KPI" ? 5 : 3;
    return {
      task,
      units: Math.max(1, Math.min(6, rawUnits)),
      originalIndex: idx,
    };
  });

  // 极端情况：超过 20 项常规任务时无法按 5% 最小步长凑 100%，按比例精确分配到 1%
  if (entries.length > 20) {
    const basePct = Math.floor(100 / entries.length);
    let remainder = 100 - basePct * entries.length;
    for (const entry of entries) {
      entry.task.level = "常规执行任务";
      entry.task.type = "CPI";
      const pct = basePct + (remainder > 0 ? 1 : 0);
      if (remainder > 0) remainder--;
      entry.task.weight = Number((pct / 100).toFixed(2));
    }
    return tasks;
  }

  const TOTAL_UNITS = 20; // 20 * 5% = 100%
  const getMinUnits = (task: PerformanceTask) => (task.type === "KPI" ? 4 : 1);
  const getMaxUnits = (task: PerformanceTask) => (task.type === "KPI" ? 6 : 4);

  // 2. 可行域前置修正 A：若下限之和 > 20（例如存在 5 条以上 KPI），将权重最低的超额 KPI 降级为常规执行任务 (CPI)
  while (entries.reduce((sum, e) => sum + getMinUnits(e.task), 0) > TOTAL_UNITS) {
    const kpiCandidates = entries
      .filter((e) => e.task.type === "KPI")
      .sort((a, b) => {
        // 优先降级“重要关键任务”而非“核心战略任务”，同等级优先降级权重最低/靠后的任务
        const levelWeightA = a.task.level === "核心战略任务" ? 1 : 0;
        const levelWeightB = b.task.level === "核心战略任务" ? 1 : 0;
        if (levelWeightA !== levelWeightB) return levelWeightA - levelWeightB;
        if (a.units !== b.units) return a.units - b.units;
        return b.originalIndex - a.originalIndex;
      });

    if (kpiCandidates.length === 0) break;
    const toDowngrade = kpiCandidates[0];
    toDowngrade.task.level = "常规执行任务";
    toDowngrade.task.type = "CPI";
    toDowngrade.units = Math.min(toDowngrade.units, 4);
  }

  // 3. 可行域前置修正 B：若上限之和 < 20（例如仅有 4 条且全为 CPI），将权重最高的 CPI 提升为重要关键任务 (KPI)
  while (entries.reduce((sum, e) => sum + getMaxUnits(e.task), 0) < TOTAL_UNITS) {
    const cpiCandidates = entries
      .filter((e) => e.task.type === "CPI")
      .sort((a, b) => {
        if (b.units !== a.units) return b.units - a.units;
        return a.originalIndex - b.originalIndex;
      });

    if (cpiCandidates.length === 0) break;
    const toPromote = cpiCandidates[0];
    toPromote.task.level = "重要关键任务";
    toPromote.task.type = "KPI";
    toPromote.units = Math.max(toPromote.units, 4);
  }

  // 4. 将每项单元数夹紧至自身合法区间 [minUnits, maxUnits]
  for (const entry of entries) {
    const minU = getMinUnits(entry.task);
    const maxU = getMaxUnits(entry.task);
    entry.units = Math.max(minU, Math.min(maxU, entry.units));
  }

  // 5. 平滑增减单元直至总和严格等于 20（100%）
  let currentSum = entries.reduce((sum, e) => sum + e.units, 0);
  let guard = 0;

  while (currentSum !== TOTAL_UNITS && guard < 100) {
    guard++;
    if (currentSum < TOTAL_UNITS) {
      // 缺口补足：优先给未达上限且当前单元数较少的项（高优任务略优先），保证分布均衡
      const growable = entries
        .filter((e) => e.units < getMaxUnits(e.task))
        .sort((a, b) => {
          const ratioA = a.units / getMaxUnits(a.task);
          const ratioB = b.units / getMaxUnits(b.task);
          if (Math.abs(ratioA - ratioB) > 0.01) return ratioA - ratioB;
          return a.originalIndex - b.originalIndex;
        });
      if (growable.length === 0) break;
      growable[0].units += 1;
      currentSum += 1;
    } else {
      // 超额扣减：优先从高于下限且当前权重最高的项扣除，保持权重阶梯自然
      const shrinkable = entries
        .filter((e) => e.units > getMinUnits(e.task))
        .sort((a, b) => {
          if (b.units !== a.units) return b.units - a.units;
          return b.originalIndex - a.originalIndex;
        });
      if (shrinkable.length === 0) break;
      shrinkable[0].units -= 1;
      currentSum -= 1;
    }
  }

  // 6. 写回精确两位小数权重（0.05 ~ 0.30）
  for (const entry of entries) {
    entry.task.weight = Number((entry.units * 0.05).toFixed(2));
  }

  return tasks;
}

/**
 * 构建“市场侧临时新增开发任务”标准扣分项（优先读取生效质量标准库）。
 */
function buildMarketDeductionTask(
  year: number,
  month: number,
  lastDay: number,
  standards: QualityStandardItem[],
): PerformanceTask {
  const matchedStd = standards.find((s) => s.categoryType.includes("市场侧") || s.categoryType.includes("临时新增"));

  const defaultMarketTarget = matchedStd
    ? normalizeMultilineClauses(matchedStd.qualityTarget)
    : "1.严格依照产品原型需求完成功能开发；\n2.Bug处理修复及时；\n3.已开发功能上线后不影响系统原有功能正常运行；\n4.满意度达到100%";

  const defaultMarketStandard = matchedStd
    ? normalizeMultilineClauses(matchedStd.qualityStandard)
    : "1.未按产品原型要求完成功能开发不得分，每遗漏一个功能扣5分，累计2个及以上不得分\n2.Bug未按时限修复（P0-P3等级定义及修复时效详见《客户/业务部门投诉衡量标准》）\n3.已开发功能因开发质量问题，造成已有功能异常、阻碍交付：扣10分/次\n4.投诉扣分标准详见《客户/业务部门投诉衡量标准》";

  return {
    type: "CPI",
    level: "常规执行任务",
    weight: "扣分项",
    category: "市场侧临时新增开发任务",
    description: "市场侧临时新增开发任务",
    time_target: `${year}年${month}月${lastDay}日`,
    count_target: "/",
    quality_target: defaultMarketTarget,
    time_standard: "/",
    count_standard: "/",
    quality_standard: defaultMarketStandard,
    matched_standard: matchedStd?.categoryType || "市场侧临时新增开发任务",
    quality_source: "standard_library",
  };
}

/**
 * 构建当常规任务少于 4 项时的规范化量化补齐任务（杜绝字面量 `\\n` 与主观词）。
 */
function buildQuantizedFallbackTask(year: number, month: number, lastDay: number, seq: number): PerformanceTask {
  const presets: Array<Pick<PerformanceTask, "category" | "description" | "quality_target" | "quality_standard">> = [
    {
      category: "缺陷跟踪与质量保障",
      description: "本月业务模块缺陷排查、回归验证与问题闭环整改",
      quality_target: "1.本月指派缺陷在规定时效内完成修复并闭环，解决率≥90%\n2.缺陷修复后不引发原有功能回归异常，出错率为0\n3.内外部反馈满意度达到100%",
      quality_standard: "1.缺陷解决率低于80%不得分，80%（含）-90%（不含）每降低1%扣1分\n2.因修复质量导致已有功能异常扣5分/次\n3.投诉扣分标准详见《客户/业务部门投诉衡量标准》",
    },
    {
      category: "技术文档与规范沉淀",
      description: "本月负责模块的设计文档、接口说明与复盘资料归档",
      quality_target: "1.交付文档结构完整，符合部门模板规范率达100%\n2.文档按期上传至部门指定知识库/服务器，漏传率为0\n3.团队评审满意度达到100%",
      quality_standard: "1.文档缺失核心章节每处扣3分，内容不具备指导价值扣5分\n2.未按时上传归档扣5分/次\n3.收到内部协作投诉扣2分/次",
    },
    {
      category: "跨部门联调与协作交付",
      description: "配合产品、测试及相关团队完成阶段性联调与上线验收支持",
      quality_target: "1.联调问题响应时间≤1小时，阻塞进度超过2小时次数为0\n2.上线交付物清单核对完整率100%，无配置遗漏\n3.协作满意度达到100%",
      quality_standard: "1.因单方响应超时或接口偏差导致项目阻塞扣3分/次\n2.上线遗漏关键配置或清单缺项扣5分/次\n3.投诉扣分标准详见《客户/业务部门投诉衡量标准》",
    },
  ];
  const preset = presets[seq % presets.length];
  return {
    type: "CPI",
    level: "常规执行任务",
    weight: 0.15,
    category: preset.category,
    description: preset.description,
    time_target: `${year}年${month}月${lastDay}日`,
    count_target: "/",
    quality_target: preset.quality_target,
    time_standard: "每延迟1天扣2分，累计逾期3天及以上该项不得分",
    count_standard: "/",
    quality_standard: preset.quality_standard,
    quality_source: "jx17_quantized",
  };
}

/**
 * 对大模型返回的原始单条任务进行字段级清洗与归一化。
 *
 * @param rawTask 原始任务对象
 * @param targetMonth 目标考核月份
 * @returns 规范化后的 PerformanceTask
 */
export function normalizeSingleTask(rawTask: Partial<PerformanceTask>, targetMonth: string): PerformanceTask {
  const { year, month, lastDay } = parseTargetMonthParts(targetMonth);
  const defaultDate = `${year}年${month}月${lastDay}日`;

  const level = VALID_LEVELS.includes((rawTask.level || "") as (typeof VALID_LEVELS)[number])
    ? (rawTask.level as string)
    : "常规执行任务";

  const matchedStandard = rawTask.matched_standard ? String(rawTask.matched_standard).trim() : undefined;
  let qualitySource: PerformanceTask["quality_source"] = undefined;
  if (matchedStandard) {
    qualitySource = "standard_library";
  } else if (
    rawTask.quality_source === "standard_library" ||
    rawTask.quality_source === "last_month_style" ||
    rawTask.quality_source === "jx17_quantized"
  ) {
    qualitySource = rawTask.quality_source;
  }

  const candidate: PerformanceTask = {
    type: resolveTypeByLevel(level),
    level,
    weight: rawTask.weight ?? 0.2,
    category: cleanLeadingIndex(String(rawTask.category || "系统工作")),
    description: cleanLeadingIndex(String(rawTask.description || "")),
    time_target: String(rawTask.time_target || "").trim() || defaultDate,
    count_target: String(rawTask.count_target || "").trim() || "/",
    quality_target: normalizeMultilineClauses(rawTask.quality_target),
    time_standard: String(rawTask.time_standard || "").trim() || "/",
    count_standard: String(rawTask.count_standard || "").trim() || "/",
    quality_standard: normalizeMultilineClauses(rawTask.quality_standard),
    matched_standard: matchedStandard,
    quality_source: qualitySource,
  };

  if (isDeductionTask(candidate)) {
    candidate.type = "CPI";
    candidate.level = "常规执行任务";
    candidate.weight = "扣分项";
  } else {
    const num = parseNumericWeight(candidate.weight);
    const rounded = num !== null ? Math.round(num * 20) / 20 : 0.2;
    candidate.weight = Math.max(0.05, Math.min(0.3, rounded));
  }

  return candidate;
}

/**
 * 在已编号消歧的质量标准库中，按模型返回的 matched_standard 文本（支持分类名、displayName 或 STD-XX 编号）精准检索对应标准。
 */
function findAnnotatedStandardByName(
  matchedName: string | undefined,
  annotatedStandards: AnnotatedQualityStandard[],
  taskTargetCount: number,
): AnnotatedQualityStandard | undefined {
  const key = (matchedName || "").trim();
  if (!key) return undefined;

  // 1. 精确匹配唯一 ID 或消歧展示名
  const exactByIdOrDisplay = annotatedStandards.find(
    (s) => s.id.toLowerCase() === key.toLowerCase() || s.displayName === key,
  );
  if (exactByIdOrDisplay) return exactByIdOrDisplay;

  // 2. 按分类名匹配（若存在重名分类如双版本“功能测试”，优先匹配条款数最接近的版本，否则选更详细的版本）
  const sameCategory = annotatedStandards.filter(
    (s) => s.categoryType.trim().toLowerCase() === key.toLowerCase(),
  );
  if (sameCategory.length === 1) return sameCategory[0];
  if (sameCategory.length > 1) {
    const exactCount = sameCategory.find((s) => s.targetClauseCount === taskTargetCount);
    if (exactCount) return exactCount;
    return [...sameCategory].sort((a, b) => b.targetClauseCount - a.targetClauseCount)[0];
  }

  // 3. 模糊包含匹配（兼容模型返回如 "STD-01:功能开发" 或 "【功能开发】" 等附带前后缀写法）
  return annotatedStandards.find(
    (s) => key.includes(s.id) || key.includes(s.categoryType) || s.categoryType.includes(key),
  );
}

/**
 * 后置质量标准库指标与扣分细则完整性守护引擎：
 * 1. 若用户手动锁定了某行标准，或任务解释说明高置信命中质量标准库却被模型遗漏/误跳过，自动建立准确绑定；
 * 2. 若模型在套用标准库时擅自删减了目标/标准条数，或丢失了标准库核心扣分细则（如“扣X分”/“不得分”/《客户/业务部门投诉衡量标准》），
 *    自动以参数化适配后的标准库原文进行无损回填补全（自动替换历史日期与 XX 占位符），确保零漏项、零弱化。
 *
 * @param tasks 常规任务列表（不含扣分项）
 * @param targetMonth 目标考核月份
 * @param position 员工岗位名称
 * @param standards 当前生效质量标准库
 * @param pinnedStandards 可选用户按行手动锁定标准映射
 */
function enforceMatchedStandardsIntegrity(
  tasks: PerformanceTask[],
  targetMonth: string,
  position: string,
  standards: QualityStandardItem[],
  pinnedStandards?: Record<number, string>,
): void {
  if (standards.length === 0) return;

  const annotatedStandards = annotateStandards(standards);
  const stdById = new Map(annotatedStandards.map((s) => [s.id, s]));

  tasks.forEach((task, idx) => {
    const lineNum = idx + 1;
    const pinnedVal = pinnedStandards?.[lineNum];

    // 若用户明确锁定该行跳过标准库，则尊重用户选择，不做标准库强制绑定
    if (pinnedVal === "__none__") {
      task.matched_standard = undefined;
      if (task.quality_source === "standard_library") {
        task.quality_source = "last_month_style";
      }
      return;
    }

    const actualTargetCount = countStandardClauses(task.quality_target);
    let boundStd: AnnotatedQualityStandard | undefined = undefined;
    let isForcePinned = false;

    // 1. 优先采用用户手动锁定的标准库条目
    if (pinnedVal && stdById.has(pinnedVal)) {
      boundStd = stdById.get(pinnedVal);
      isForcePinned = true;
    }

    // 2. 其次查找模型声明命中的标准库条目
    if (!boundStd && task.matched_standard) {
      boundStd = findAnnotatedStandardByName(task.matched_standard, annotatedStandards, actualTargetCount);
    }

    // 3. 若模型未声明命中任何标准，但该任务的解释说明在全字段分析中高置信（score >= 7.0）命中标准库，自动补全绑定
    if (!boundStd) {
      const topMatches = rankStandardsForDescription(
        `${task.category || ""} ${task.description || ""}`,
        position,
        annotatedStandards,
        7.0,
        1,
      );
      if (topMatches.length > 0) {
        boundStd = topMatches[0].standard;
      }
    }

    if (!boundStd) return;

    task.matched_standard = boundStd.categoryType;
    task.quality_source = "standard_library";

    const actualStdCount = countStandardClauses(task.quality_standard);
    const stdRequiresComplaintRef = boundStd.qualityStandard.includes("客户/业务部门投诉衡量标准");
    const stdRequiresDeduction = /扣\s*\d+\s*分|不得分/.test(boundStd.qualityStandard);

    const targetTruncated = boundStd.targetClauseCount > 0 && actualTargetCount < boundStd.targetClauseCount;
    const standardTruncated = boundStd.standardClauseCount > 0 && actualStdCount < boundStd.standardClauseCount;
    const lostDeductionCore =
      (stdRequiresDeduction && !/扣\s*\d+\s*分|不得分/.test(task.quality_standard || "")) ||
      (stdRequiresComplaintRef && !(task.quality_standard || "").includes("投诉衡量标准"));

    // 当发生条款删减、扣分核心丢失，或用户强制锁定且原本未按该标准生成时，自动参数化回填完整指标与扣分细则
    if (targetTruncated || standardTruncated || lostDeductionCore || (isForcePinned && actualStdCount !== boundStd.standardClauseCount)) {
      const adapted = adaptStandardClausesForTask(boundStd, task.description, targetMonth);
      if (targetTruncated || (isForcePinned && actualTargetCount !== boundStd.targetClauseCount)) {
        task.quality_target = adapted.qualityTarget;
      }
      if (standardTruncated || lostDeductionCore || (isForcePinned && actualStdCount !== boundStd.standardClauseCount)) {
        task.quality_standard = adapted.qualityStandard;
      }
    }
  });
}

/**
 * 全量正式员工任务列表确定性后置处理管线：
 * 字段清洗 -> 解释说明与质量标准库指标/扣分完整性守护 -> 去重/补齐市场侧扣分项 -> 保障至少 4 项常规任务 -> 数学完备权重配平 -> 扣分项置底排序。
 *
 * @param rawTasks 模型输出的原始任务数组
 * @param targetMonth 考核月份（YYYY-MM）
 * @param standards 当前生效质量标准库
 * @param includeMarketTask 是否需要确保包含“市场侧临时新增开发任务”扣分项
 * @param position 可选员工岗位名称（用于高置信标准库补全匹配）
 * @param pinnedStandards 可选用户按行手动锁定标准映射
 * @returns 100% 合规的规范化任务数组
 */
export function normalizeFormalTasks(
  rawTasks: Partial<PerformanceTask>[],
  targetMonth: string,
  standards: QualityStandardItem[],
  includeMarketTask: boolean,
  position = "",
  pinnedStandards?: Record<number, string>,
): PerformanceTask[] {
  const { year, month, lastDay } = parseTargetMonthParts(targetMonth);

  // 1. 逐项基础清洗（序号剥离、\\n 换行修复、类型同步、默认值兜底）
  let tasks: PerformanceTask[] = (Array.isArray(rawTasks) ? rawTasks : [])
    .filter((item) => item && typeof item === "object")
    .map((item) => normalizeSingleTask(item, targetMonth));

  // 2. 处理“市场侧临时新增开发任务”扣分项：防止重复出现，并按配置决定是否自动补齐
  const marketTasks: PerformanceTask[] = [];
  const otherTasks: PerformanceTask[] = [];
  for (const t of tasks) {
    if (isDeductionTask(t)) {
      // 保留首个市场侧扣分项，过滤重复项
      if (marketTasks.length === 0) {
        marketTasks.push(t);
      }
    } else {
      otherTasks.push(t);
    }
  }

  // 2.1 对常规任务执行标准库指标与扣分细则完整性守护（防止模型漏配或擅自删减标准库扣分条款）
  enforceMatchedStandardsIntegrity(otherTasks, targetMonth, position, standards, pinnedStandards);

  if (includeMarketTask && marketTasks.length === 0) {
    marketTasks.push(buildMarketDeductionTask(year, month, lastDay, standards));
  }

  // 3. 保障至少有 4 项常规考核任务（因为单项上限 30%，少于 4 项无法凑满 100%）
  let fallbackIdx = 0;
  while (otherTasks.length < 4) {
    otherTasks.push(buildQuantizedFallbackTask(year, month, lastDay, fallbackIdx));
    fallbackIdx++;
  }

  // 4. 将常规任务与扣分项（置底）重新组装，并执行数学完备权重配平
  tasks = [...otherTasks, ...marketTasks];
  rebalanceTaskWeights(tasks);

  // 5. 最终兜底：确保所有 description / category 绝对无前缀序号
  for (const t of tasks) {
    t.description = cleanLeadingIndex(t.description);
    t.category = cleanLeadingIndex(t.category || "/");
  }

  return tasks;
}
