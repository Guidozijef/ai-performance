/**
 * @fileoverview 内容生成引擎核心类型定义模块。
 * 统一规范大模型请求配置、流式进度回调、生成偏好参数、质量标准库预匹配以及结果质量自检数据结构。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

import type { LLMProvider } from "../../store";
import type { PerformanceTask, QualityStandardItem } from "../excelHelper";

/**
 * AI 客户端统一请求配置接口
 */
export interface GeminiConfig {
  /** 模型服务商类型（gemini | deepseek | qwen | openai | zhipu | custom） */
  provider?: LLMProvider;
  /** API 密钥（custom 本地免密端点可为空） */
  apiKey: string;
  /** 接口基础 URL (Base URL) */
  baseUrl?: string;
  /** 备用 API 代理网关地址（保持向后兼容） */
  proxyUrl?: string;
  /** 调用的模型名称 */
  model?: string;
  /** 全局系统提示词，用于设定 AI 的角色和整体考核基准 */
  systemInstruction?: string;
}

/**
 * 流式生成阶段标识
 * - connecting: 正在建立连接与发送提示词
 * - thinking: 思考/推理模型正在内部推理阶段（如 DeepSeek-R1、Gemini 2.5 Thinking）
 * - streaming: 正在接收结构化内容流
 * - retrying: 遇到限流或网络抖动正在自动重试
 * - parsing: 正在执行 JSON 修复、规则配平与质量自检
 */
export type GenerationPhase = "connecting" | "thinking" | "streaming" | "retrying" | "parsing";

/**
 * 流式生成实时进度载荷
 */
export interface GenerationProgress {
  /** 当前所处阶段 */
  phase: GenerationPhase;
  /** 面向用户展示的状态文案 */
  message: string;
  /** 已接收的有效正文字符数 */
  receivedChars: number;
  /** 已接收的思考过程字符数（仅推理模型） */
  thinkingChars: number;
  /** 实时估算已生成的任务条目数量（通过扫描 JSON 流中的 "description" 出现次数得出） */
  estimatedTasks: number;
  /** 当前重试次数（0 表示首次请求） */
  retryAttempt: number;
}

/**
 * 大模型网络请求调用选项接口
 */
export interface DispatchOptions {
  /** 单次请求总超时时间（毫秒），默认 120000ms（2 分钟） */
  timeoutMs?: number;
  /** 流式空闲超时时间（毫秒，连续无新数据到达时触发），默认 60000ms */
  stallTimeoutMs?: number;
  /** 外部传入的 AbortSignal，用于支持手动取消或中断旧请求 */
  abortSignal?: AbortSignal;
  /** 是否尝试启用 SSE 流式接收，默认 true */
  enableStream?: boolean;
  /** 是否要求 JSON 结构化输出（Gemini responseMimeType / OpenAI json_object），默认 true */
  jsonMode?: boolean;
  /** Gemini 原生结构化输出 JSON Schema（仅直连 Gemini 时注入） */
  geminiResponseSchema?: Record<string, unknown>;
  /** 最大自动重试次数（针对 429/5xx 抖动），默认 2 */
  maxRetries?: number;
  /** 实时流式进度回调 */
  onProgress?: (progress: GenerationProgress) => void;
}

/**
 * 绩效内容生成量化严格度风格
 * - balanced: 标准均衡（兼顾业务实操与客观扣分细则，推荐默认）
 * - strict: 严格量化（强化里程碑、出错率/通过率红线与阶梯扣分力度）
 * - concise: 精简高效（条文精练紧凑，适合快速审阅与打印）
 */
export type GenerationStrictness = "balanced" | "strict" | "concise";

/**
 * 正式员工绩效生成控制选项
 */
export interface FormalGenerationPreferences {
  /** 量化严格度风格 */
  strictness: GenerationStrictness;
  /**
   * 市场侧临时新增开发任务（扣分项）策略：
   * - auto: 按岗位名称智能判定（开发/研发/GIS/前端/后端/算法等自动附带，纯测试/运维/行政不附带）
   * - include: 强制附带
   * - exclude: 强制不附带
   */
  marketTaskMode: "auto" | "include" | "exclude";
  /** 本次推导的额外定制要求（例如：“重点突出无人机V2.2验收，所有时间节点设为25日前”） */
  extraInstruction: string;
  /**
   * 按行手动锁定/指定的质量标准库映射（可选）：
   * 键为 1-based 工作行号，值为标准 ID（如 "STD-01"）或 "__none__"（强制不匹配标准库，走上月风格）。
   */
  pinnedStandards?: Record<number, string>;
}

/**
 * 带唯一编号与条目统计特征的增强质量标准库条目
 */
export interface AnnotatedQualityStandard extends QualityStandardItem {
  /** 唯一标识，如 STD-01 */
  id: string;
  /** 消歧后的展示名称（同名分类会自动附加条数特征，如“功能测试（4条细则版）”） */
  displayName: string;
  /** 质量目标分条数量 */
  targetClauseCount: number;
  /** 质量标准分条数量 */
  standardClauseCount: number;
}

/**
 * 单条质量标准库匹配评分明细（含置信度与命中理由，用于解释说明精准匹配与前端透视）
 */
export interface StandardMatchCandidate {
  /** 命中的标准库条目 */
  standard: AnnotatedQualityStandard;
  /** 综合相关性得分 */
  score: number;
  /** 匹配置信度：high 为强命中，medium 为推荐候选 */
  confidence: "high" | "medium";
  /** 可读命中原因（如分类词、指标正文特征词、业务动作意图） */
  matchedReasons: string[];
}

/**
 * 从上月绩效回顾中提炼出的单条“质量目标 + 质量标准”写法风格范本
 */
export interface LastMonthQualityStyleSample {
  /** 上月任务板块名称 */
  category: string;
  /** 上月任务描述摘要 */
  description: string;
  /** 上月质量目标范本 */
  qualityTarget: string;
  /** 上月质量标准（扣分细则）范本 */
  qualityStandard: string;
}

/**
 * 单行用户输入工作内容预匹配到的候选标准库项（含详细打分、用户锁定项及未命中时的上月风格参考线索）
 */
export interface WorkLineStandardHint {
  /** 1-based 行号 */
  lineIndex: number;
  /** 清洗去序号后的原始工作内容 */
  cleanedLine: string;
  /** 命中的最相关候选标准列表（按相关性降序，最多 2 条） */
  candidates: AnnotatedQualityStandard[];
  /** 带置信度与命中理由的排序匹配明细（最多 3 条） */
  rankedMatches: StandardMatchCandidate[];
  /** 用户在界面为该行显式锁定的质量标准库条目（优先级最高） */
  pinnedStandard?: AnnotatedQualityStandard;
  /** 用户是否显式指定该行跳过标准库（直接走上月风格/四维量化） */
  forceSkipStandard?: boolean;
  /** 当标准库未高置信命中时，从上月绩效中匹配到的最相似参考任务（可选） */
  lastMonthReference?: LastMonthQualityStyleSample;
}

/**
 * 质量自检单条问题定义
 */
export interface QualityAuditIssue {
  /** 严重级别：error 为阻塞合规红线，warning 为建议优化提示 */
  severity: "error" | "warning";
  /** 问题编码 */
  code:
    | "WEIGHT_SUM"
    | "WEIGHT_MAX"
    | "CPI_WEIGHT_MAX"
    | "KPI_WEIGHT_MIN"
    | "TYPE_LEVEL_MISMATCH"
    | "LINE_COUNT_MISMATCH"
    | "SUBJECTIVE_WORD"
    | "LACK_QUANTIFICATION"
    | "CLAUSE_COUNT_MISMATCH"
    | "STANDARD_CLAUSE_DRIFT"
    | "STALE_PLACEHOLDER";
  /** 面向用户的中文描述 */
  message: string;
  /** 关联任务行下标（0-based）；若为全局问题则为 undefined */
  taskIndex?: number;
}

/**
 * 绩效生成结果综合质量自检报告
 */
export interface QualityAuditReport {
  /** 综合质量合规分（0~100） */
  score: number;
  /** 阻塞性硬规则错误（对应 5 项核心权重与类型约束） */
  blockingErrors: QualityAuditIssue[];
  /** 非阻塞性内容优化建议（主观词、条数对齐、历史脏日期、漏行提示等） */
  warnings: QualityAuditIssue[];
  /** 按任务下标分组的问题映射表，便于表格逐行高亮 */
  taskIssues: Record<number, QualityAuditIssue[]>;
  /** 识别到的用户输入有效行数 */
  inputLineCount: number;
  /** 生成的常规任务总数（不含扣分项） */
  normalTaskCount: number;
}

/**
 * 单行任务 AI 局部润色/重生成请求参数
 */
export interface SingleTaskRefineRequest {
  /** 被考核人姓名 */
  employeeName: string;
  /** 员工岗位名称 */
  position: string;
  /** 考核月份（YYYY-MM） */
  targetMonth: string;
  /** 待润色的当前任务数据 */
  currentTask: PerformanceTask;
  /** 同表其他任务列表（用于保持风格统一且避免重复） */
  siblingTasks: PerformanceTask[];
  /** 员工上月绩效回顾文本（无标准库命中时用于承袭上月质量写法风格） */
  lastMonthPerformance?: string;
  /** 用户输入的定向修改/润色指令 */
  userInstruction: string;
  /** 当前生效的质量标准库 */
  standards: QualityStandardItem[];
  /** 量化严格度 */
  strictness?: GenerationStrictness;
}

/**
 * 单行任务 AI 局部润色/重生成返回结果
 */
export interface SingleTaskRefineResult {
  success: boolean;
  task?: PerformanceTask;
  message?: string;
}

/**
 * AI 生成结果单条数据定义（通用自定义模板映射模式）
 */
export interface AIGeneratedResult {
  /** 单元格坐标与生成内容的映射，例如 { "C8": 92, "A10": "表现优秀" } */
  cellData: Record<string, string | number>;
  /** 生成过程中的提示信息或错误信息 */
  message?: string;
  /** 是否成功 */
  success: boolean;
}

/**
 * 正式员工绩效智能生成响应定义
 */
export interface FormalPerformanceResult {
  name: string;
  position: string;
  tasks: PerformanceTask[];
  success: boolean;
  message?: string;
  /** 自动生成的质量自检报告 */
  auditReport?: QualityAuditReport;
}
