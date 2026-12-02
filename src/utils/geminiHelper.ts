/**
 * @fileoverview AI 绩效内容生成统一门面（Facade）模块。
 * 整合底层传输层（llmTransport）、Prompt 构建器（promptBuilder）、JSON 自愈解析器（jsonRepair）、
 * 确定性权重与规则引擎（taskNormalizer）以及实时质量自检器（qualityAuditor），
 * 对外提供向后兼容且高可用的全量生成、单行 AI 局部润色与通用模板映射生成接口。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

import type { CellMapping, PerformanceTask, QualityStandardItem } from "./excelHelper";
import { hasValidAICredentials } from "../store";
import { extractAndRepairJson } from "./generation/jsonRepair";
import {
  dispatchLLMRequest,
  fetchAvailableModels,
  resolveChatCompletionsUrl,
  resolveModelsUrl,
} from "./generation/llmTransport";
import {
  buildFormalPrompt,
  buildGenericMappingPrompt,
  buildSingleTaskRefinePrompt,
  FORMAL_GEMINI_RESPONSE_SCHEMA,
  SINGLE_TASK_GEMINI_RESPONSE_SCHEMA,
} from "./generation/promptBuilder";
import { auditFormalTasks } from "./generation/qualityAuditor";
import {
  adaptStandardClausesForTask,
  annotateStandards,
  extractLastMonthStyleSamples,
  isDevPositionByTitle,
  matchWorkLinesToStandards,
  parseWorkInputLines,
  rankStandardsForDescription,
} from "./generation/standardMatcher";
import {
  getNormalTasksTotalWeight,
  normalizeFormalTasks,
  normalizeSingleTask,
  rebalanceTaskWeights,
  resolveTypeByLevel,
} from "./generation/taskNormalizer";
import type {
  AIGeneratedResult,
  DispatchOptions,
  FormalGenerationPreferences,
  FormalPerformanceResult,
  GeminiConfig,
  SingleTaskRefineRequest,
  SingleTaskRefineResult,
} from "./generation/types";

// 统一重导出核心类型与工具函数，方便业务组件与 Composable 按需引入
export type {
  AIGeneratedResult,
  AnnotatedQualityStandard,
  DispatchOptions,
  FormalGenerationPreferences,
  FormalPerformanceResult,
  GeminiConfig,
  GenerationPhase,
  GenerationProgress,
  GenerationStrictness,
  QualityAuditIssue,
  QualityAuditReport,
  SingleTaskRefineRequest,
  SingleTaskRefineResult,
  StandardMatchCandidate,
  WorkLineStandardHint,
} from "./generation/types";

export {
  adaptStandardClausesForTask,
  annotateStandards,
  auditFormalTasks,
  dispatchLLMRequest,
  extractLastMonthStyleSamples,
  fetchAvailableModels,
  getNormalTasksTotalWeight,
  isDevPositionByTitle,
  matchWorkLinesToStandards,
  parseWorkInputLines,
  rankStandardsForDescription,
  rebalanceTaskWeights,
  resolveChatCompletionsUrl,
  resolveModelsUrl,
  resolveTypeByLevel,
};

/**
 * 向后兼容导出：从大模型原始文本中鲁棒提取并修复 JSON。
 *
 * @param rawText 大模型返回文本
 * @returns 解析后的对象或数组
 */
export function extractJsonFromResponse<T = any>(rawText: string): T {
  return extractAndRepairJson<T>(rawText);
}

/**
 * 校验当前 AI 配置是否具备发起请求的必要凭据（支持 custom 无 Key 端点）。
 *
 * @param config AI 配置对象
 * @returns 错误提示文案，校验通过返回空字符串
 */
function validateAICredentials(config: GeminiConfig): string {
  const ok = hasValidAICredentials({
    provider: config.provider || "gemini",
    apiKey: config.apiKey || "",
    baseUrl: config.baseUrl || "",
    proxyUrl: config.proxyUrl || "",
  });
  if (!ok) {
    return config.provider === "custom"
      ? "自定义模型请先在系统设置中填写有效的接口基础地址 (Base URL)。"
      : "未配置 API Key，请先在系统设置中填写 API Key。";
  }
  return "";
}

/**
 * 调用大模型 API 生成单个员工的绩效字段内容（通用自定义单元格映射模式）。
 *
 * @param config AI 客户端配置
 * @param employeeInput 员工基本数据及工作描述（键值对）
 * @param aiMappings 需要 AI 生成的单元格映射列表
 * @param options 网络调用选项（超时、流式进度、中止信号）
 * @returns Promise<AIGeneratedResult> 返回生成的单元格数据对象
 */
export async function generateEmployeePerformance(
  config: GeminiConfig,
  employeeInput: Record<string, string | number>,
  aiMappings: CellMapping[],
  options?: DispatchOptions,
): Promise<AIGeneratedResult> {
  const credError = validateAICredentials(config);
  if (credError) {
    return { cellData: {}, message: credError, success: false };
  }

  if (aiMappings.length === 0) {
    return {
      cellData: {},
      message: "未配置任何需要 AI 生成的单元格映射。",
      success: false,
    };
  }

  const prompt = buildGenericMappingPrompt(employeeInput, aiMappings);

  try {
    const generatedText = await dispatchLLMRequest(config, prompt, 0.5, {
      timeoutMs: 90_000,
      enableStream: true,
      jsonMode: true,
      ...options,
    });
    const cellData = extractAndRepairJson<Record<string, string | number>>(generatedText);

    // 校验并规整返回数据，覆盖所有目标单元格坐标
    const validatedData: Record<string, string | number> = {};
    for (const mapping of aiMappings) {
      const ref = mapping.cellRef;
      if (cellData && ref in cellData && cellData[ref] !== null && cellData[ref] !== undefined) {
        validatedData[ref] = cellData[ref];
      } else {
        validatedData[ref] = "";
      }
    }

    return {
      cellData: validatedData,
      success: true,
    };
  } catch (error: any) {
    console.error("通用映射模式 API 调用异常:", error);
    return {
      cellData: {},
      message: error?.message || "调用 API 时发生未知错误。",
      success: false,
    };
  }
}

/**
 * 调用大模型 API 为正式员工生成月度绩效任务列表。
 * 集成：
 * - 智能标准库预匹配与历史脏日期参数化替换；
 * - SSE 流式实时进度推送与 Gemini Schema 强约束；
 * - JSON 容错自愈（若首轮返回结构损坏则自动发起低温度修复重试一次）；
 * - 数学完备权重配平 + 实时质量自检报告。
 *
 * @param config AI 客户端配置
 * @param name 员工姓名
 * @param position 员工岗位
 * @param lastMonthPerformance 上个月绩效内容 (文本)
 * @param thisMonthWorkContent 本月工作安排及内容 (文本)
 * @param targetMonth 考核月份，格式为 YYYY-MM
 * @param standards 绩效质量标准库条目列表
 * @param options 调用选项（超时、流式回调、中止信号等）
 * @param preferences 可选生成偏好（严格度、市场侧扣分项策略、额外指令）
 * @returns Promise<FormalPerformanceResult> 返回规范化后的员工姓名、岗位、任务数组与质量自检报告
 */
export async function generateFormalPerformance(
  config: GeminiConfig,
  name: string,
  position: string,
  lastMonthPerformance: string,
  thisMonthWorkContent: string,
  targetMonth: string,
  standards: QualityStandardItem[] = [],
  options?: DispatchOptions,
  preferences?: Partial<FormalGenerationPreferences>,
): Promise<FormalPerformanceResult> {
  const credError = validateAICredentials(config);
  if (credError) {
    return {
      name,
      position,
      tasks: [],
      success: false,
      message: credError,
    };
  }

  const strictness = preferences?.strictness ?? "balanced";
  const marketTaskMode = preferences?.marketTaskMode ?? "auto";
  const includeMarketTask =
    marketTaskMode === "include"
      ? true
      : marketTaskMode === "exclude"
        ? false
        : isDevPositionByTitle(position);

  const prompt = buildFormalPrompt({
    name,
    position,
    lastMonthPerformance,
    thisMonthWorkContent,
    targetMonth,
    standards,
    includeMarketTask,
    strictness,
    extraInstruction: preferences?.extraInstruction,
    pinnedStandards: preferences?.pinnedStandards,
  });

  const dispatchOpts: DispatchOptions = {
    timeoutMs: 120_000,
    stallTimeoutMs: 60_000,
    enableStream: true,
    jsonMode: true,
    geminiResponseSchema: FORMAL_GEMINI_RESPONSE_SCHEMA,
    maxRetries: 2,
    ...options,
  };

  try {
    let generatedText = await dispatchLLMRequest(config, prompt, strictness === "strict" ? 0.25 : 0.35, dispatchOpts);
    let parsedData: { name?: string; position?: string; tasks?: Partial<PerformanceTask>[] };

    try {
      parsedData = extractAndRepairJson(generatedText);
      if (!parsedData || !Array.isArray(parsedData.tasks) || parsedData.tasks.length === 0) {
        throw new Error("返回 JSON 中缺少非空的 tasks 数组。");
      }
    } catch (parseErr) {
      // 若用户已主动取消则不再修复重试
      if (options?.abortSignal?.aborted) {
        throw parseErr;
      }
      // 自动 JSON 损坏自愈重试一次（降低温度以提升结构稳定性）
      console.warn("首次 JSON 解析失败，自动发起低温度格式修复重试:", parseErr);
      options?.onProgress?.({
        phase: "retrying",
        message: "返回 JSON 格式异常，正在自动发起一次结构修复重试...",
        receivedChars: 0,
        thinkingChars: 0,
        estimatedTasks: 0,
        retryAttempt: 1,
      });
      generatedText = await dispatchLLMRequest(
        config,
        `${prompt}\n\n【格式纠正提醒】：上次输出未能解析为有效 JSON，请务必仅输出标准 JSON 对象且包含非空 tasks 数组，严禁附带任何额外解释。`,
        0.15,
        { ...dispatchOpts, maxRetries: 0 },
      );
      parsedData = extractAndRepairJson(generatedText);
    }

    const rawTasks = Array.isArray(parsedData?.tasks) ? parsedData.tasks : [];
    const tasks = normalizeFormalTasks(
      rawTasks,
      targetMonth,
      standards,
      includeMarketTask,
      position,
      preferences?.pinnedStandards,
    );
    const auditReport = auditFormalTasks(tasks, thisMonthWorkContent, targetMonth, standards);

    return {
      // 保留用户已填写/回填的姓名与岗位，仅在为空时采用模型返回值
      name: (name || "").trim() || parsedData?.name || "",
      position: (position || "").trim() || parsedData?.position || "",
      tasks,
      success: true,
      auditReport,
    };
  } catch (error: any) {
    console.error("正式员工绩效生成异常:", error);
    return {
      name,
      position,
      tasks: [],
      success: false,
      message: error?.message || "生成正式员工绩效时发生未知错误。",
    };
  }
}

/**
 * 调用大模型对单条绩效考核任务执行局部 AI 润色 / 定向重写。
 *
 * @param config AI 客户端配置
 * @param request 单行润色上下文与用户微调要求
 * @param options 网络调用选项
 * @returns Promise<SingleTaskRefineResult> 返回优化后的单条规范任务
 */
export async function refineSingleFormalTask(
  config: GeminiConfig,
  request: SingleTaskRefineRequest,
  options?: DispatchOptions,
): Promise<SingleTaskRefineResult> {
  const credError = validateAICredentials(config);
  if (credError) {
    return { success: false, message: credError };
  }

  const prompt = buildSingleTaskRefinePrompt(request);

  try {
    const generatedText = await dispatchLLMRequest(config, prompt, 0.3, {
      timeoutMs: 90_000,
      stallTimeoutMs: 45_000,
      enableStream: true,
      jsonMode: true,
      geminiResponseSchema: SINGLE_TASK_GEMINI_RESPONSE_SCHEMA,
      maxRetries: 1,
      ...options,
    });

    const parsed = extractAndRepairJson<{ task?: Partial<PerformanceTask> } & Partial<PerformanceTask>>(generatedText);
    const rawTask = parsed?.task && typeof parsed.task === "object" ? parsed.task : parsed;
    if (!rawTask || typeof rawTask !== "object") {
      throw new Error("模型未返回合法的任务对象结构。");
    }

    const normalized = normalizeSingleTask(rawTask, request.targetMonth);
    return {
      success: true,
      task: normalized,
    };
  } catch (error: any) {
    console.error("单行任务 AI 润色异常:", error);
    return {
      success: false,
      message: error?.message || "单行任务润色失败，请稍后重试。",
    };
  }
}
