/**
 * @fileoverview 全局状态管理模块。
 * 基于 Vue 3 的 reactive 与 ref，实现轻量级、无依赖的状态共享与持久化。
 * 存储 API 配置、Excel 模板、字段映射关系以及批量员工绩效生成的状态。
 * 遵循 Google TypeScript 编码标准。
 */

import { reactive, ref, shallowRef, watch } from "vue";
import type { CellMapping, PerformanceTask, QualityStandardItem } from "../utils/excelHelper";
import { DEFAULT_FORMAL_COMPANY, DEFAULT_FORMAL_DEPARTMENT, DEFAULT_FORMAL_EVALUATOR, DEFAULT_FORMAL_EVALUATOR_DEPARTMENT, DEFAULT_FORMAL_EVALUATOR_POSITION } from "../utils/excelHelper";

/**
 * 安全从 localStorage 读取并解析 JSON，防范脏数据导致应用启动白屏崩溃。
 *
 * @param key 缓存键名
 * @param fallback 解析失败或无数据时返回的默认值
 * @returns 解析后的数据或默认值
 */
function safeStorageGetJson<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch (err) {
    console.warn(`读取本地缓存 [${key}] 失败，已自动降级为默认配置:`, err);
    return fallback;
  }
}

/**
 * 安全将数据写入 localStorage，防范容量超限（QuotaExceededError）或隐私模式异常。
 *
 * @param key 缓存键名
 * @param value 待存储的值（字符串将直接写入，其余类型自动序列化为 JSON）
 */
function safeStorageSet(key: string, value: unknown): void {
  try {
    const serialized = typeof value === "string" ? value : JSON.stringify(value);
    localStorage.setItem(key, serialized);
  } catch (err) {
    console.warn(`写入本地缓存 [${key}] 失败（可能超出浏览器存储上限）:`, err);
  }
}

/**
 * 员工绩效行数据结构
 */
export interface EmployeeRow {
  /** 唯一标识 */
  id: string;
  /** 用户输入的单元格数据，键为单元格坐标，值为输入内容，如 { "B3": "张三" } */
  inputs: Record<string, string | number>;
  /** AI 生成的单元格数据，键为单元格坐标，如 { "C8": 95, "A10": "表现优秀" } */
  aiOutputs: Record<string, string | number>;
  /** 当前行生成状态：idle-闲置，generating-生成中，success-成功，error-失败 */
  status: "idle" | "generating" | "success" | "error";
  /** 发生错误时的异常描述 */
  errorMessage?: string;
  /** 生成的个人 Excel 文件名 */
  fileName?: string;
  /** 生成的个人 Excel 文件二进制缓存 */
  outputBuffer?: ArrayBuffer | null;
}

// 缓存键名常量
const STORAGE_KEYS = {
  GEMINI_CONFIG: "ai_performance_gemini_config",
  CELL_MAPPINGS: "ai_performance_cell_mappings",
  PERFORMANCE_MONTH: "ai_performance_month",
  AVAILABLE_MODELS: "ai_performance_available_models",
};

/**
 * 获取本地系统的当前月份，格式为 YYYY-MM。
 * 采用本地时间 API 以防范 UTC 时区导致的前后天月份偏差问题。
 * @returns {string} 本地当前年月字符串
 */
const initMonth = (): string => {
  const d = new Date();
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, "0");
  return `${year}-${month}`;
};

// 全局响应式考核月份变量，自 localStorage 初始化，若无则默认为当前月
let savedMonth: string | null = null;
try {
  savedMonth = localStorage.getItem(STORAGE_KEYS.PERFORMANCE_MONTH);
} catch {
  savedMonth = null;
}
export const performanceMonth = shallowRef(savedMonth || initMonth());

// 监听月份变化并将其同步保存至本地缓存中
watch(performanceMonth, (newVal) => {
  safeStorageSet(STORAGE_KEYS.PERFORMANCE_MONTH, newVal);
});

// 可用的 API 模型列表，从本地 localStorage 初始化（安全容错解析）
export const availableModels = ref<string[]>(safeStorageGetJson<string[]>(STORAGE_KEYS.AVAILABLE_MODELS, []));

// 监听模型列表变化并保存至本地缓存
watch(
  availableModels,
  (newModels) => {
    safeStorageSet(STORAGE_KEYS.AVAILABLE_MODELS, newModels);
  },
  { deep: true },
);

/** 支持的主流大模型服务商标识 */
export type LLMProvider = "gemini" | "deepseek" | "qwen" | "openai" | "zhipu" | "custom";

/**
 * 服务商预置配置项定义
 */
export interface ProviderPreset {
  id: LLMProvider;
  name: string;
  badge: string;
  defaultBaseUrl: string;
  defaultModel: string;
  presetModels: string[];
  keyPlaceholder: string;
  keyHelpText: string;
  keyUrl: string;
  isDirectGemini?: boolean;
}

/**
 * 常见主流大模型预置字典
 */
export const LLM_PROVIDERS: Record<LLMProvider, ProviderPreset> = {
  gemini: {
    id: "gemini",
    name: "Google Gemini",
    badge: "官方直连",
    defaultBaseUrl: "https://generativelanguage.googleapis.com",
    defaultModel: "gemini-2.5-flash",
    presetModels: ["gemini-2.5-flash", "gemini-2.5-pro", "gemini-2.0-flash", "gemini-1.5-flash", "gemini-1.5-pro"],
    keyPlaceholder: "AIzaSy...",
    keyHelpText: "支持浏览器直连免跨域，获取 API Key：",
    keyUrl: "https://aistudio.google.com/app/apikey",
    isDirectGemini: true,
  },
  deepseek: {
    id: "deepseek",
    name: "DeepSeek",
    badge: "深度求索",
    defaultBaseUrl: "https://api.deepseek.com/v1",
    defaultModel: "deepseek-chat",
    presetModels: ["deepseek-chat", "deepseek-reasoner"],
    keyPlaceholder: "sk-...",
    keyHelpText: "支持 DeepSeek-V3 与 R1 深度思考推理，获取 API Key：",
    keyUrl: "https://platform.deepseek.com/api_keys",
  },
  qwen: {
    id: "qwen",
    name: "通义千问",
    badge: "阿里百炼",
    defaultBaseUrl: "https://dashscope.aliyuncs.com/compatible-mode/v1",
    defaultModel: "qwen-plus",
    presetModels: ["qwen-plus", "qwen-turbo", "qwen-max", "qwen-long", "qwen2.5-72b-instruct"],
    keyPlaceholder: "sk-...",
    keyHelpText: "阿里云百炼兼容模式，获取 API Key：",
    keyUrl: "https://bailian.console.aliyun.com/",
  },
  openai: {
    id: "openai",
    name: "ChatGPT",
    badge: "OpenAI",
    defaultBaseUrl: "https://api.openai.com/v1",
    defaultModel: "gpt-4o",
    presetModels: ["gpt-4o", "gpt-4o-mini", "gpt-4.5-preview", "o3-mini", "gpt-4-turbo"],
    keyPlaceholder: "sk-...",
    keyHelpText: "官方 OpenAI 或第三方反代网关，获取 API Key：",
    keyUrl: "https://platform.openai.com/api-keys",
  },
  zhipu: {
    id: "zhipu",
    name: "智谱 AI",
    badge: "GLM大模型",
    defaultBaseUrl: "https://open.bigmodel.cn/api/paas/v4",
    defaultModel: "glm-4-flash",
    presetModels: ["glm-4-flash", "glm-4-plus", "glm-4-air", "glm-4"],
    keyPlaceholder: "请输入智谱 API Key",
    keyHelpText: "glm-4-flash 高性价比推荐，获取 API Key：",
    keyUrl: "https://bigmodel.cn/usercenter/apikeys",
  },
  custom: {
    id: "custom",
    name: "自定义大模型",
    badge: "自定义 URL",
    defaultBaseUrl: "",
    defaultModel: "",
    presetModels: [],
    keyPlaceholder: "请输入 API Key（可为空）",
    keyHelpText: "支持 OneAPI、NewAPI、Ollama、vLLM 或私有部署端点",
    keyUrl: "",
  },
};

/**
 * 全局 AI 配置数据接口
 */
export interface AIConfig {
  /** 当前选中的服务商类型 */
  provider: LLMProvider;
  /** 当前 API 密钥 */
  apiKey: string;
  /** 接口基础 URL (Base URL) */
  baseUrl: string;
  /** 备用/代理网关地址（保持与 baseUrl 互通，向后兼容） */
  proxyUrl: string;
  /** 调用的模型名称 */
  model: string;
  /** 全局系统提示词 */
  systemInstruction: string;
  /** 针对各服务商独立记忆保存的 API Key 映射字典 */
  providerKeys: Record<string, string>;
  /** 针对各服务商独立记忆保存的 Base URL 映射字典 */
  providerUrls: Record<string, string>;
}

// 1. API 配置状态（从 localStorage 安全初始化或使用默认值）
const parsedConfig = safeStorageGetJson<Partial<AIConfig>>(STORAGE_KEYS.GEMINI_CONFIG, {});

const initialProvider: LLMProvider = (parsedConfig.provider as LLMProvider) || "gemini";
const defaultPreset = LLM_PROVIDERS[initialProvider] || LLM_PROVIDERS.gemini;

export const geminiConfig = reactive<AIConfig>({
  provider: initialProvider,
  apiKey: parsedConfig.apiKey || "",
  baseUrl: parsedConfig.baseUrl || parsedConfig.proxyUrl || defaultPreset.defaultBaseUrl,
  proxyUrl: parsedConfig.proxyUrl || parsedConfig.baseUrl || defaultPreset.defaultBaseUrl,
  model: parsedConfig.model || defaultPreset.defaultModel,
  systemInstruction: parsedConfig.systemInstruction || "你是一个专业、严谨且富有建设性眼光的企业HR绩效评定官。请基于员工的工作汇报，产出符合规范的评分与总结。",
  providerKeys: parsedConfig.providerKeys || {},
  providerUrls: parsedConfig.providerUrls || {},
});

// 向后兼容别名
export const aiConfig = geminiConfig;

/**
 * 判断当前大模型配置是否满足调用前置条件。
 * 说明：对于官方商业服务商要求必填 API Key；对于 custom 自定义端点（如本地 Ollama/vLLM）允许无 Key，仅需配置有效的 Base URL。
 *
 * @param config 当前 AI 配置对象（默认读取全局 geminiConfig）
 * @returns 是否允许发起大模型请求
 */
export function hasValidAICredentials(config: Pick<AIConfig, "provider" | "apiKey" | "baseUrl" | "proxyUrl"> = geminiConfig): boolean {
  if (config.apiKey && config.apiKey.trim().length > 0) {
    return true;
  }
  const effectiveUrl = (config.baseUrl || config.proxyUrl || "").trim();
  return config.provider === "custom" && effectiveUrl.length > 0;
}

// 监听 API 配置变化并持久化
watch(
  () => ({ ...geminiConfig }),
  (newConfig) => {
    safeStorageSet(STORAGE_KEYS.GEMINI_CONFIG, newConfig);
  },
  { deep: true },
);

// 2. 单元格映射关系状态（从 localStorage 安全初始化或使用默认值）
const defaultCellMappings: CellMapping[] = [
  { cellRef: "B3", fieldName: "name", label: "员工姓名", type: "input" },
  { cellRef: "B4", fieldName: "department", label: "所属部门", type: "input" },
  { cellRef: "A6", fieldName: "work_summary", label: "本月工作总结", type: "input" },
  { cellRef: "C8", fieldName: "quality_score", label: "工作质量评分 (1-100)", type: "ai", aiInstruction: "根据工作总结，给出1-100的工作质量数字评分，必须只输出纯数字" },
  { cellRef: "D8", fieldName: "efficiency_score", label: "工作效率评分 (1-100)", type: "ai", aiInstruction: "根据工作总结，给出1-100的工作效率数字评分，必须只输出纯数字" },
  { cellRef: "A10", fieldName: "hr_review", label: "HR详细考核评语", type: "ai", aiInstruction: "针对该员工的工作总结，生成一段150字以内的、专业的、客观中立的HR绩效考核评语" },
];
export const cellMappings = ref<CellMapping[]>(safeStorageGetJson<CellMapping[]>(STORAGE_KEYS.CELL_MAPPINGS, defaultCellMappings));

// 监听映射变化并持久化
watch(
  cellMappings,
  (newMappings) => {
    safeStorageSet(STORAGE_KEYS.CELL_MAPPINGS, newMappings);
  },
  { deep: true },
);

/** 预置默认模板路径与名称常量 */
export const DEFAULT_TEMPLATE_NAME = "正式员工绩效表单套表-JX1.7.xlsx";
export const DEFAULT_TEMPLATE_PATH = "/正式员工绩效表单套表-JX1.7.xlsx";

/** 绩效质量标准库路径与名称常量 */
export const DEFAULT_STANDARDS_NAME = "绩效质量标准库.xlsx";
export const DEFAULT_STANDARDS_PATH = "/绩效质量标准库.xlsx";

// 3. 上传或预置的 Excel 模板状态
export const excelTemplate = reactive<{
  fileName: string;
  buffer: ArrayBuffer | null;
  isCustom: boolean;
}>({
  fileName: "",
  buffer: null,
  isCustom: false,
});

// 3.1 绩效质量标准库状态
/** 系统预置默认质量标准库条目 */
export const defaultQualityStandards = ref<QualityStandardItem[]>([]);
/** 用户自定义上传的质量标准库条目 */
export const customQualityStandards = ref<QualityStandardItem[]>([]);
/** 用户自定义质量标准库文件名 */
export const customStandardsFileName = shallowRef<string>("");
/** 当前生效的质量标准库条目列表（默认库与自定义库合并后的完整集合） */
export const qualityStandards = ref<QualityStandardItem[]>([]);
/** 标准库是否已完成初次载入 */
export const qualityStandardsLoaded = shallowRef<boolean>(false);

/**
 * 设置系统默认标准库，并同步更新当前生效标准库
 *
 * @param defaults 系统预置标准库列表
 */
export function setDefaultQualityStandards(defaults: QualityStandardItem[]): void {
  defaultQualityStandards.value = defaults;
  qualityStandardsLoaded.value = true;
  // 若当前尚未上传自定义库，生效列表直接使用默认库
  if (customQualityStandards.value.length === 0) {
    qualityStandards.value = [...defaults];
  } else {
    // 若已存在自定义库，重新执行合并计算
    mergeQualityStandards(customQualityStandards.value, customStandardsFileName.value);
  }
}

/**
 * 合并自定义质量标准库与系统默认标准库
 *
 * 业务合并规则：
 * 1. 遍历默认标准库；
 * 2. 若自定义标准库中存在相同业务类型（忽略大小写及首尾空格），则优先采用自定义库条目替换该分类（覆盖扣分与目标）；
 * 3. 自定义库中新增的业务类型，全量追加到生效列表末尾；
 * 4. 默认库中未被自定义覆盖的其他标准全量保留，实现两库融合。
 *
 * @param customList 用户上传解析出的标准条目列表
 * @param fileName 自定义文件名称
 */
export function mergeQualityStandards(customList: QualityStandardItem[], fileName?: string): void {
  customQualityStandards.value = customList;
  if (fileName) {
    customStandardsFileName.value = fileName;
  }

  // 1. 建立自定义分类分组映射表 (categoryKey -> QualityStandardItem[])
  const customGroups = new Map<string, QualityStandardItem[]>();
  customList.forEach((item) => {
    const key = item.categoryType.trim().toLowerCase();
    if (key) {
      if (!customGroups.has(key)) {
        customGroups.set(key, []);
      }
      customGroups.get(key)!.push({
        ...item,
        isCustom: true,
      });
    }
  });

  const merged: QualityStandardItem[] = [];
  const replacedCategories = new Set<string>();

  // 2. 遍历默认标准库，若该分类在自定义库中存在，则用自定义库的所有条目替换
  defaultQualityStandards.value.forEach((defItem) => {
    const key = defItem.categoryType.trim().toLowerCase();
    if (customGroups.has(key)) {
      if (!replacedCategories.has(key)) {
        // 将自定义库中该分类对应的全部条目加入生效列表
        const customItems = customGroups.get(key)!;
        merged.push(...customItems);
        replacedCategories.add(key);
      }
      // 同一分类下默认库的其余旧条目被自定义条目替换，跳过不重复添加
    } else {
      // 默认库中未被覆盖的标准条目原样保留
      merged.push({
        ...defItem,
        isCustom: false,
      });
    }
  });

  // 3. 将自定义库中全新的业务分类追加到生效列表末尾
  customGroups.forEach((items, key) => {
    if (!replacedCategories.has(key)) {
      merged.push(...items);
      replacedCategories.add(key);
    }
  });

  qualityStandards.value = merged;
}

/**
 * 重置为系统默认质量标准库（清除用户上传的自定义标准）
 */
export function resetQualityStandardsToDefault(): void {
  customQualityStandards.value = [];
  customStandardsFileName.value = "";
  qualityStandards.value = [...defaultQualityStandards.value];
}

// 4. 员工列表数据
export const employees = ref<EmployeeRow[]>([]);

/**
 * 添加一个空白的员工数据行
 */
export function addEmployee(): void {
  const newRow: EmployeeRow = {
    id: crypto.randomUUID(),
    inputs: {},
    aiOutputs: {},
    status: "idle",
  };

  // 初始化输入项对应的键值为空字符串
  cellMappings.value.forEach((m) => {
    if (m.type === "input") {
      newRow.inputs[m.cellRef] = "";
    } else {
      newRow.aiOutputs[m.cellRef] = "";
    }
  });

  employees.value.push(newRow);
}

/**
 * 移除指定员工数据行
 * @param id 员工行唯一标识
 */
export function removeEmployee(id: string): void {
  employees.value = employees.value.filter((emp) => emp.id !== id);
}

/**
 * 清空所有员工数据
 */
export function clearEmployees(): void {
  employees.value = [];
}

/**
 * 重置所有员工的生成状态为待生成
 */
export function resetGenerationStatus(): void {
  employees.value.forEach((emp) => {
    emp.status = "idle";
    emp.errorMessage = undefined;
    emp.outputBuffer = null;
    emp.fileName = undefined;
    // 清空 AI 的输出值
    cellMappings.value.forEach((m) => {
      if (m.type === "ai") {
        emp.aiOutputs[m.cellRef] = "";
      }
    });
  });
}

// ==========================================
// 5. 正式员工特定模板数据状态与操作
// ==========================================

/**
 * 正式员工行数据结构
 */
export interface FormalEmployeeRow {
  /** 唯一标识 */
  id: string;
  /** 所属公司 (回写到 D2) */
  company?: string;
  /** 员工姓名 (回写到 D3) */
  name: string;
  /** 所属部门 (回写到 H3) */
  department?: string;
  /** 岗位名称 (回写到 L3) */
  position: string;
  /** 考核人姓名 (回写到 D4) */
  evaluator?: string;
  /** 考核人所属部门 (回写到 H4) */
  evaluatorDepartment?: string;
  /** 考核人岗位 (回写到 L4) */
  evaluatorPosition?: string;
  /** 上个月绩效回顾 */
  lastMonthPerformance: string;
  /** 上月 Excel 导入回填摘要（用于展示已自动回填的头部字段信息） */
  lastImportSummary?: string;
  /** 本月工作内容计划 */
  thisMonthWorkContent: string;
  /** AI 生成的计划任务列表 */
  tasks: PerformanceTask[];
  /** 生成历史版本快照栈（仅保存在内存中，用于一键撤销恢复上一版任务） */
  taskHistory?: PerformanceTask[][];
  /** 当前行生成状态：idle-闲置，generating-生成中，success-成功，error-失败 */
  status: "idle" | "generating" | "success" | "error";
  /** 发生错误时的异常描述 */
  errorMessage?: string;
  /** 生成的个人 Excel 文件名 */
  fileName?: string;
  /** 生成的个人 Excel 文件二进制缓存 */
  outputBuffer?: ArrayBuffer | null;
}

// 缓存键名
const STORAGE_KEYS_FORMAL = {
  FORMAL_EMPLOYEES: "ai_performance_formal_employees",
};

export const formalEmployees = ref<FormalEmployeeRow[]>(safeStorageGetJson<FormalEmployeeRow[]>(STORAGE_KEYS_FORMAL.FORMAL_EMPLOYEES, []));

// 自动持久化正式员工数据
watch(
  formalEmployees,
  (newFormal) => {
    // 过滤掉二进制 buffer 缓存与历史版本快照，避免超出 localStorage 空间限制
    const stripped = newFormal.map((emp) => ({
      ...emp,
      outputBuffer: null,
      taskHistory: undefined,
      // 刷新页面后若上次处于 generating 挂起态，恢复为 idle 或 success
      status: emp.status === "generating" ? (emp.tasks.length > 0 ? "success" : "idle") : emp.status,
    }));
    safeStorageSet(STORAGE_KEYS_FORMAL.FORMAL_EMPLOYEES, stripped);
  },
  { deep: true },
);

/**
 * 添加一位空白的正式员工（预置图示标准固定的公司、部门、考核人及岗位信息）
 */
export function addFormalEmployee(): void {
  formalEmployees.value.push({
    id: crypto.randomUUID(),
    company: DEFAULT_FORMAL_COMPANY,
    name: "杨砚翔",
    department: DEFAULT_FORMAL_DEPARTMENT,
    position: "APP开发工程师",
    evaluator: DEFAULT_FORMAL_EVALUATOR,
    evaluatorDepartment: DEFAULT_FORMAL_EVALUATOR_DEPARTMENT,
    evaluatorPosition: DEFAULT_FORMAL_EVALUATOR_POSITION,
    lastMonthPerformance: "",
    thisMonthWorkContent: "",
    tasks: [],
    status: "idle",
  });
}

/**
 * 移除指定正式员工
 * @param id 唯一标识
 */
export function removeFormalEmployee(id: string): void {
  formalEmployees.value = formalEmployees.value.filter((emp) => emp.id !== id);
}

/**
 * 清空所有正式员工
 */
export function clearFormalEmployees(): void {
  formalEmployees.value = [];
}

/**
 * 重置所有正式员工的生成状态
 */
export function resetFormalGenerationStatus(): void {
  formalEmployees.value.forEach((emp) => {
    emp.status = "idle";
    emp.errorMessage = undefined;
    emp.outputBuffer = null;
    emp.fileName = undefined;
    emp.tasks = [];
  });
}
