/**
 * @fileoverview 绩效生成内容实时质量自检器（Quality Auditor）。
 * 负责对 AI 生成或人工编辑后的绩效任务列表执行客观、确定性质量审计：
 * 1. 五项核心合规红线检查（总权重=100%、单项≤30%、CPI≤20%、KPI≥20%、等级与KPI/CPI严格对应）；
 * 2. 用户输入行数与生成常规任务数 1:1 覆盖检查；
 * 3. 禁用主观模糊词扫描（智能放行与企业标准库原文完全一致的规范用语，避免误报）；
 * 4. 质量目标与质量标准分条序号数目一致性检查；
 * 5. 标准库历史残留脏日期（如非 8 月却出现“8月27日”）及 “XX” 占位符检测。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

import type { PerformanceTask, QualityStandardItem } from "../excelHelper";
import { parseTargetMonthParts } from "./promptBuilder";
import { countStandardClauses, parseWorkInputLines } from "./standardMatcher";
import { getNormalTasksTotalWeight, isDeductionTask, parseNumericWeight, resolveTypeByLevel } from "./taskNormalizer";
import type { QualityAuditIssue, QualityAuditReport } from "./types";

/** 严禁在自建及仿写量化指标中出现的典型空泛主观判断词汇字典 */
const BANNED_SUBJECTIVE_WORDS = [
  "积极主动",
  "认真细致",
  "认真负责",
  "态度端正",
  "配合度高",
  "沟通良好",
  "协作顺畅",
  "团队协作好",
  "工作量饱满",
  "高效率",
  "高质量",
  "高标准",
  "保质保量",
  "按时保质",
  "较好完成",
  "基本完成",
  "尽量",
  "尽可能",
  "力争",
  "尽快",
  "及时响应",
  "及时处理",
  "无明显",
  "无重大",
  "界面美观",
  "运行流畅",
  "稳定可靠",
  "逻辑清晰",
  "文档清晰",
  "有效提升",
  "显著提升",
  "大幅提升",
  "全面提升",
  "符合预期",
  "达到预期",
  "充分满足",
  "表现优秀",
  "效果良好",
];

/** 判定质量目标具备客观可量化或明确事实核验边界的正则（数字/百分比/比较符/明确时效或归档闭环） */
const OBJECTIVE_TARGET_METRIC_RE = /\d+%?|[≥≤<>]|为0|零容忍|100%|通过|验收|归档|上传|闭环|覆盖率|出错率|解决率|有效率|响应时间|工作日|小时|分钟|天内|日前|禅道|原型/;

/** 判定质量标准具备明确扣分或不得分规则的正则 */
const OBJECTIVE_STANDARD_DEDUCTION_RE = /扣\s*\d+\s*分|\d+\s*分\s*\/|不得分|衡量标准|每降|每少|每遗漏|每延迟|每处扣|每次扣/;

/**
 * 检查当前任务是否命中了标准库原文中的某个词条，避免对公司标准库既有表述产生误报。
 *
 * @param phrase 待检测主观词
 * @param standards 生效质量标准库
 * @returns 该词是否本身存在于标准库原文中
 */
function existsInStandardsLibrary(phrase: string, standards: QualityStandardItem[]): boolean {
  return standards.some((s) => s.qualityTarget.includes(phrase) || s.qualityStandard.includes(phrase));
}

/**
 * 对正式员工绩效任务列表执行全面质量自检并输出结构化报告。
 *
 * @param tasks 当前任务列表
 * @param userWorkContent 用户输入的本月工作安排原文
 * @param targetMonth 目标考核月份（YYYY-MM）
 * @param standards 当前生效的企业质量标准库
 * @returns QualityAuditReport 包含综合评分、阻塞红线、优化建议及逐行问题映射
 */
export function auditFormalTasks(
  tasks: PerformanceTask[],
  userWorkContent: string,
  targetMonth: string,
  standards: QualityStandardItem[] = [],
): QualityAuditReport {
  const blockingErrors: QualityAuditIssue[] = [];
  const warnings: QualityAuditIssue[] = [];
  const taskIssues: Record<number, QualityAuditIssue[]> = {};

  const pushIssue = (issue: QualityAuditIssue) => {
    if (issue.severity === "error") {
      blockingErrors.push(issue);
    } else {
      warnings.push(issue);
    }
    if (issue.taskIndex !== undefined) {
      if (!taskIssues[issue.taskIndex]) {
        taskIssues[issue.taskIndex] = [];
      }
      taskIssues[issue.taskIndex].push(issue);
    }
  };

  const inputLines = parseWorkInputLines(userWorkContent);
  const normalTasks = tasks.filter((t) => !isDeductionTask(t));

  if (tasks.length === 0) {
    return {
      score: 0,
      blockingErrors,
      warnings,
      taskIssues,
      inputLineCount: inputLines.length,
      normalTaskCount: 0,
    };
  }

  // 1. 红线 1：常规考核任务总权重必须刚好等于 100%
  const totalWeight = getNormalTasksTotalWeight(tasks);
  if (Math.abs(totalWeight - 1.0) > 0.001) {
    pushIssue({
      severity: "error",
      code: "WEIGHT_SUM",
      message: `常规考核任务总权重为 ${Math.round(totalWeight * 100)}%，必须刚好等于 100%（已自动排除扣分项）。`,
    });
  }

  // 2. 软提示：输入行数 1:1 映射核对
  if (inputLines.length > 0 && normalTasks.length < inputLines.length) {
    pushIssue({
      severity: "warning",
      code: "LINE_COUNT_MISMATCH",
      message: `您输入了 ${inputLines.length} 行工作内容，当前常规考核任务为 ${normalTasks.length} 项，疑似存在内容合并或漏项，建议核对。`,
    });
  }

  const { month } = parseTargetMonthParts(targetMonth);

  // 3. 逐行审计：合规红线 + 内容质量细则
  tasks.forEach((task, index) => {
    const seq = index + 1;
    const expectedType = resolveTypeByLevel(task.level);

    // 3.1 等级与类型双向一致性检查（修复原代码只检查 CPI 未检查 KPI 的漏检问题）
    if (task.type !== expectedType) {
      pushIssue({
        severity: "error",
        code: "TYPE_LEVEL_MISMATCH",
        taskIndex: index,
        message: `第 ${seq} 项为「${task.level}」，指标类型当前为 ${task.type}，必须设为 ${expectedType}。`,
      });
    }

    // 3.2 常规任务权重边界检查（跳过扣分项）
    if (!isDeductionTask(task)) {
      const w = parseNumericWeight(task.weight) ?? 0;

      if (w > 0.30001) {
        pushIssue({
          severity: "error",
          code: "WEIGHT_MAX",
          taskIndex: index,
          message: `第 ${seq} 项「${task.category || "指标"}」权重为 ${Math.round(w * 100)}%，超过单项上限 30%。`,
        });
      }

      if ((task.level === "常规执行任务" || task.level === "辅助零散任务" || task.type === "CPI") && w > 0.20001) {
        pushIssue({
          severity: "error",
          code: "CPI_WEIGHT_MAX",
          taskIndex: index,
          message: `第 ${seq} 项常规/辅助任务 (CPI) 权重为 ${Math.round(w * 100)}%，不能超过 20%。`,
        });
      }

      if ((task.level === "重要关键任务" || task.level === "核心战略任务") && w < 0.1999) {
        pushIssue({
          severity: "error",
          code: "KPI_WEIGHT_MIN",
          taskIndex: index,
          message: `第 ${seq} 项「${task.level}」权重为 ${Math.round(w * 100)}%，低于最低占比要求 20%。`,
        });
      }
    }

    // 3.3 质量目标与质量标准条款数目一致性检查 + 已匹配标准库的条款完整性漂移检查
    const targetClauses = countStandardClauses(task.quality_target);
    const standardClauses = countStandardClauses(task.quality_standard);
    if (targetClauses > 0 && standardClauses > 0 && targetClauses !== standardClauses) {
      pushIssue({
        severity: "warning",
        code: "CLAUSE_COUNT_MISMATCH",
        taskIndex: index,
        message: `第 ${seq} 项质量目标（${targetClauses} 条）与质量标准（${standardClauses} 条）分条数目不对称，建议对齐扣分细则。`,
      });
    }

    if (task.matched_standard && standards.length > 0) {
      const matchedEntries = standards.filter(
        (s) => s.categoryType.trim().toLowerCase() === task.matched_standard!.trim().toLowerCase(),
      );
      if (matchedEntries.length > 0) {
        // 只要命中任一版本的条数即视为完整匹配（兼容双版本“功能测试”）
        const matchesAnyVersion = matchedEntries.some(
          (entry) =>
            targetClauses >= countStandardClauses(entry.qualityTarget) &&
            standardClauses >= countStandardClauses(entry.qualityStandard),
        );
        if (!matchesAnyVersion) {
          const refEntry = matchedEntries[0];
          pushIssue({
            severity: "warning",
            code: "STANDARD_CLAUSE_DRIFT",
            taskIndex: index,
            message: `第 ${seq} 项已关联标准库「${refEntry.categoryType}」（需 ${countStandardClauses(refEntry.qualityTarget)} 条目标/${countStandardClauses(refEntry.qualityStandard)} 条扣分），当前仅 ${targetClauses} 条/${standardClauses} 条，可点击行内 🎯 快捷补全。`,
          });
        }
      }
    }

    // 3.4 扫描残留主观模糊词汇（仅当该词不在标准库原文中时报警，杜绝自建/仿写条款带入主观判断）
    const combinedQuality = `${task.quality_target || ""} ${task.quality_standard || ""}`;
    const hitSubjective = BANNED_SUBJECTIVE_WORDS.filter(
      (word) => combinedQuality.includes(word) && !existsInStandardsLibrary(word, standards),
    );
    if (hitSubjective.length > 0) {
      pushIssue({
        severity: "warning",
        code: "SUBJECTIVE_WORD",
        taskIndex: index,
        message: `第 ${seq} 项包含主观模糊措辞（${hitSubjective.join("、")}），建议点击该行“AI 润色”改写为可量化指标。`,
      });
    }

    // 3.5 可量化红线检测：核验质量目标是否具备客观可核验数值/边界，质量标准是否具备明确扣分/不得分规则
    const targetText = (task.quality_target || "").trim();
    const standardText = (task.quality_standard || "").trim();
    const lackTargetMetric = targetText.length > 0 && !OBJECTIVE_TARGET_METRIC_RE.test(targetText);
    const lackStandardRule = standardText.length > 0 && !OBJECTIVE_STANDARD_DEDUCTION_RE.test(standardText);
    if (lackTargetMetric || lackStandardRule) {
      const missingParts = [
        lackTargetMetric ? "质量目标缺少可量化数值或客观核验边界" : "",
        lackStandardRule ? "质量标准缺少明确扣分分值或不得分红线" : "",
      ].filter(Boolean);
      pushIssue({
        severity: "warning",
        code: "LACK_QUANTIFICATION",
        taskIndex: index,
        message: `第 ${seq} 项${missingParts.join("、")}，存在主观打分风险，建议点击该行“AI 润色”强制量化。`,
      });
    }

    // 3.6 检测标准库未替换的占位符（XX）或跨月残留旧日期（如非 8 月出现“8月27日”）
    const allText = `${task.description || ""} ${task.quality_target || ""} ${task.quality_standard || ""}`;
    const staleReasons: string[] = [];
    if (/XX|xx/.test(allText)) {
      staleReasons.push("包含未替换占位符“XX”");
    }
    if (month !== 8 && allText.includes("8月27日")) {
      staleReasons.push("残留标准库历史日期“8月27日”");
    }
    if (/\\n/.test(allText)) {
      staleReasons.push("存在未解析的字面量“\\n”换行符");
    }
    if (staleReasons.length > 0) {
      pushIssue({
        severity: "warning",
        code: "STALE_PLACEHOLDER",
        taskIndex: index,
        message: `第 ${seq} 项${staleReasons.join("且")}，建议修正。`,
      });
    }
  });

  // 4. 计算 0~100 综合质量分
  const deduction = blockingErrors.length * 20 + warnings.length * 5;
  const score = Math.max(0, 100 - deduction);

  return {
    score,
    blockingErrors,
    warnings,
    taskIssues,
    inputLineCount: inputLines.length,
    normalTaskCount: normalTasks.length,
  };
}
