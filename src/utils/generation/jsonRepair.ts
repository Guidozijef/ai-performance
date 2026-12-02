/**
 * @fileoverview 大模型响应 JSON 鲁棒提取与自愈解析工具。
 * 解决推理模型（DeepSeek-R1 / Qwen / Gemini Thinking）输出 <think> 思考标签、
 * Markdown 代码块、尾逗号以及字符串内部未转义换行符导致的 JSON.parse 失败问题。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

/**
 * 剥离推理/思考模型输出的思考链标签块（如 <think>...</think>、<thought>...</thought>）。
 * 防止思考文本中偶然出现的花括号 `{` 破坏后续 JSON 边界提取。
 *
 * @param rawText 模型返回的原始文本
 * @returns 清除思考过程后的纯净正文
 */
export function stripReasoningTags(rawText: string): string {
  if (!rawText) return "";
  let cleaned = rawText
    .replace(/<think>[\s\S]*?<\/think>/gi, "")
    .replace(/<thought>[\s\S]*?<\/thought>/gi, "")
    .replace(/<reasoning>[\s\S]*?<\/reasoning>/gi, "");

  // 若存在未闭合的 <think> 标签（例如被截断），且其前已有内容则截去尾部思考片段
  const unclosedThinkIdx = cleaned.search(/<(?:think|thought|reasoning)>/i);
  if (unclosedThinkIdx > 0) {
    cleaned = cleaned.slice(0, unclosedThinkIdx);
  }
  return cleaned.trim();
}

/**
 * 尝试对轻微畸形的 JSON 字符串执行确定性语法自愈：
 * 1. 移除对象与数组末尾多余的尾随逗号（`,}` / `,]`）；
 * 2. 将字符串字面量内部裸露的真实换行符/回车符/制表符转义为 `\n` / `\r` / `\t`。
 *
 * @param candidate 候选 JSON 片段
 * @returns 修复后的 JSON 字符串
 */
function repairCommonJsonSyntax(candidate: string): string {
  // 1. 逐字符状态机：仅在 JSON 字符串引号内部转义裸控制字符
  let inString = false;
  let escaped = false;
  let out = "";

  for (let i = 0; i < candidate.length; i++) {
    const ch = candidate[i];
    if (inString) {
      if (escaped) {
        out += ch;
        escaped = false;
      } else if (ch === "\\") {
        out += ch;
        escaped = true;
      } else if (ch === '"') {
        out += ch;
        inString = false;
      } else if (ch === "\n") {
        out += "\\n";
      } else if (ch === "\r") {
        out += "\\r";
      } else if (ch === "\t") {
        out += "\\t";
      } else {
        out += ch;
      }
    } else {
      if (ch === '"') {
        inString = true;
      }
      out += ch;
    }
  }

  // 2. 清理对象或数组闭合前的多余尾逗号
  out = out.replace(/,\s*([}\]])/g, "$1");
  return out;
}

/**
 * 使用括号栈精确扫描文本中第一个配平的顶层 JSON 对象 `{...}` 或数组 `[...]`。
 * 相比贪婪正则 `/\{[\s\S]*\}/`，能够避免在 JSON 后方附带解释说明文字且包含花括号时误截。
 *
 * @param text 待扫描文本
 * @param openChar 起始界定符（'{' 或 '['）
 * @returns 提取到的首个配平片段，未找到返回 null
 */
function extractBalancedBlock(text: string, openChar: "{" | "["): string | null {
  const closeChar = openChar === "{" ? "}" : "]";
  const startIdx = text.indexOf(openChar);
  if (startIdx === -1) return null;

  let depth = 0;
  let inString = false;
  let escaped = false;

  for (let i = startIdx; i < text.length; i++) {
    const ch = text[i];
    if (inString) {
      if (escaped) {
        escaped = false;
      } else if (ch === "\\") {
        escaped = true;
      } else if (ch === '"') {
        inString = false;
      }
      continue;
    }

    if (ch === '"') {
      inString = true;
    } else if (ch === openChar) {
      depth++;
    } else if (ch === closeChar) {
      depth--;
      if (depth === 0) {
        return text.slice(startIdx, i + 1);
      }
    }
  }

  return null;
}

/**
 * 尝试直接解析或在语法修复后解析单段 JSON 字符串。
 *
 * @param candidate 候选 JSON 文本
 * @returns 成功返回解析结果与标记，失败返回 null
 */
function tryParseWithRepair<T>(candidate: string): { ok: true; value: T } | { ok: false } {
  const trimmed = candidate.trim();
  if (!trimmed) return { ok: false };

  try {
    return { ok: true, value: JSON.parse(trimmed) as T };
  } catch {
    // 尝试确定性语法修复后二次解析
    try {
      const repaired = repairCommonJsonSyntax(trimmed);
      return { ok: true, value: JSON.parse(repaired) as T };
    } catch {
      return { ok: false };
    }
  }
}

/**
 * 从大模型返回的原始文本中鲁棒提取并解析 JSON 数据。
 * 解析策略按精准度降序依次尝试：
 * 1. 剥离思考标签后直接解析 / 语法自愈解析；
 * 2. 提取 Markdown 代码块（支持多个代码块遍历）解析；
 * 3. 使用括号配平扫描器提取首个完整顶层 `{...}` 或 `[...]` 解析；
 * 4. 兜底使用首尾大括号/中括号截取并自愈解析。
 *
 * @param rawText 大模型返回的原始文本内容
 * @returns 解析得到的 JavaScript 对象或数组
 */
export function extractAndRepairJson<T = any>(rawText: string): T {
  if (!rawText || typeof rawText !== "string") {
    throw new Error("模型未返回有效文本内容。");
  }

  const cleaned = stripReasoningTags(rawText);
  if (!cleaned) {
    throw new Error("模型仅返回了思考过程，未能输出有效的 JSON 结果，请点击重新推导。");
  }

  // 1. 直接解析（含常见语法自愈）
  const direct = tryParseWithRepair<T>(cleaned);
  if (direct.ok) return direct.value;

  // 2. 遍历所有 Markdown 代码块 ```json ... ``` 或 ``` ... ```
  const codeBlockMatches = [...cleaned.matchAll(/```(?:json)?\s*([\s\S]*?)\s*```/gi)];
  for (const match of codeBlockMatches) {
    if (match[1]) {
      const parsed = tryParseWithRepair<T>(match[1]);
      if (parsed.ok) return parsed.value;
    }
  }

  // 3. 精确括号配平扫描（优先对象，再数组）
  const balancedObj = extractBalancedBlock(cleaned, "{");
  if (balancedObj) {
    const parsed = tryParseWithRepair<T>(balancedObj);
    if (parsed.ok) return parsed.value;
  }

  const balancedArr = extractBalancedBlock(cleaned, "[");
  if (balancedArr) {
    const parsed = tryParseWithRepair<T>(balancedArr);
    if (parsed.ok) return parsed.value;
  }

  // 4. 最终兜底：贪婪匹配最外层花括号或中括号
  const greedyObj = cleaned.match(/\{[\s\S]*\}/);
  if (greedyObj?.[0]) {
    const parsed = tryParseWithRepair<T>(greedyObj[0]);
    if (parsed.ok) return parsed.value;
  }

  const greedyArr = cleaned.match(/\[[\s\S]*\]/);
  if (greedyArr?.[0]) {
    const parsed = tryParseWithRepair<T>(greedyArr[0]);
    if (parsed.ok) return parsed.value;
  }

  throw new Error(`未能从模型响应中提取出合法的 JSON 内容。片段预览：${cleaned.slice(0, 160)}...`);
}
