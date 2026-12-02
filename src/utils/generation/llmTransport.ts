/**
 * @fileoverview 统一大模型网络传输层（支持 Gemini 原生与 OpenAI 兼容协议）。
 * 核心特性：
 * 1. 安全传输：Gemini 原生接口改用 `x-goog-api-key` 请求头，彻底根除 API Key 暴露于 URL 查询字符串的安全隐患；
 * 2. SSE 流式响应：原生支持 Gemini (`:streamGenerateContent?alt=sse`) 与 OpenAI (`stream: true`) 实时进度回传，自动兼容非流式 JSON 降级；
 * 3. 推理/思考模型适配：准确过滤 Gemini 2.5 Thinking 的 `thought: true` 分片，并识别 OpenAI/DeepSeek-R1/Qwen 的 `reasoning_content`；
 * 4. 结构化输出与自动降级：Gemini 注入 `responseSchema`，OpenAI 启用 `response_format: { type: "json_object" }` 并在遇 400 不兼容时自动降级重试；
 * 5. 高可用重试与防泄漏：内置 429/5xx 指数退避重试、流式空闲超时检测，并在 finally 中严格清理定时器与 AbortSignal 监听器。
 * 遵循 Google TypeScript 编码标准，包含详细中文注释。
 */

import type { DispatchOptions, GeminiConfig, GenerationPhase } from "./types";

/**
 * 脱敏错误文本中可能意外回显的 API Key，防止敏感凭据泄露到日志或界面提示。
 *
 * @param text 原始错误信息
 * @param apiKey 当前密钥
 * @returns 脱敏后的错误文本
 */
function sanitizeErrorText(text: string, apiKey?: string): string {
  if (!text) return "";
  let safe = text.replace(/([?&]key=)[^&\s"']+/gi, "$1***");
  if (apiKey && apiKey.trim().length >= 6) {
    safe = safe.split(apiKey.trim()).join("***");
  }
  return safe;
}

/**
 * 判断模型是否为已知推理/思考类模型（部分此类模型不支持 temperature 或 response_format 参数）。
 *
 * @param model 模型名称
 * @returns 是否为推理类模型
 */
function isOpenAIReasoningModel(model: string): boolean {
  return /^(o1|o3|o4)([-_]|$)|deepseek-reasoner/i.test((model || "").trim());
}

/**
 * 将任意 Base URL 安全规范化解析为标准 /chat/completions 请求端点。
 *
 * @param baseUrl 用户输入的 API 基础地址
 * @returns 完整的 chat completions 请求 URL
 */
export function resolveChatCompletionsUrl(baseUrl: string): string {
  const url = (baseUrl || "").trim().replace(/\/+$/, "");
  if (!url) {
    return "https://api.openai.com/v1/chat/completions";
  }
  if (url.endsWith("/chat/completions")) {
    return url;
  }
  if (url.endsWith("/v1") || url.includes("/v1/") || url.includes("/v1beta") || url.includes("/paas/v4")) {
    return `${url}/chat/completions`;
  }
  return `${url}/v1/chat/completions`;
}

/**
 * 将任意 Base URL 安全规范化解析为标准 /models 请求端点。
 *
 * @param baseUrl 用户输入的 API 基础地址
 * @returns 完整的 models 查询 URL
 */
export function resolveModelsUrl(baseUrl: string): string {
  let url = (baseUrl || "").trim().replace(/\/+$/, "");
  if (url.endsWith("/models")) {
    return url;
  }
  if (url.endsWith("/chat/completions")) {
    url = url.replace(/\/chat\/completions$/, "");
  }
  if (url.endsWith("/v1") || url.includes("/v1/") || url.includes("/v1beta") || url.includes("/paas/v4")) {
    return `${url}/models`;
  }
  return `${url}/v1/models`;
}

/**
 * 在 Vite 开发环境下将第三方 OpenAI 兼容端点重写为本地 `/cors-proxy` 代理请求，规避浏览器跨域限制。
 *
 * @param rawUrl 原始目标 URL
 * @param headers 请求头对象（原地补充 X-Target-Url）
 * @returns 最终 fetch 请求路径
 */
function applyDevCorsProxyIfNeeded(rawUrl: string, headers: Record<string, string>): string {
  if (!import.meta.env.DEV) {
    return rawUrl;
  }
  try {
    const urlObj = new URL(rawUrl);
    const pathnameAndSearch = `${urlObj.pathname.replace(/\/$/, "")}${urlObj.search}`;
    headers["X-Target-Url"] = urlObj.origin;
    return `/cors-proxy${pathnameAndSearch}`.replace(/^\/cors-proxy\/+/, "/cors-proxy/");
  } catch {
    return rawUrl;
  }
}

/**
 * 从 Gemini 单个 JSON 响应体中安全提取有效正文文本（跳过 `thought: true` 思考分片）。
 *
 * @param data Gemini 响应对象
 * @returns 包含有效正文与思考文本的元组
 */
function extractGeminiParts(data: any): { text: string; thinking: string } {
  const parts = data?.candidates?.[0]?.content?.parts;
  if (!Array.isArray(parts)) {
    return { text: "", thinking: "" };
  }
  let text = "";
  let thinking = "";
  for (const part of parts) {
    if (!part || typeof part.text !== "string") continue;
    if (part.thought === true) {
      thinking += part.text;
    } else {
      text += part.text;
    }
  }
  return { text, thinking };
}

/**
 * 统计文本流中已出现的 `"description"` 字段个数，用于实时估算已生成的任务条目数。
 *
 * @param text 累计正文
 * @returns 估算任务条数
 */
function estimateTasksFromPartialJson(text: string): number {
  const matches = text.match(/"description"\s*:/g);
  return matches ? matches.length : 0;
}

/**
 * 可中断的异步延时函数（用于指数退避重试等待）。
 *
 * @param ms 等待毫秒数
 * @param signal 可选外部中止信号
 */
function sleepWithAbort(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(new Error("用户已手动终止本次推导。"));
      return;
    }
    const onAbort = () => {
      clearTimeout(timer);
      reject(new Error("用户已手动终止本次推导。"));
    };
    const timer = setTimeout(() => {
      signal?.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    signal?.addEventListener("abort", onAbort, { once: true });
  });
}

/**
 * 执行单次大模型请求（自动识别 SSE 流式响应与普通 JSON 响应）。
 */
async function executeSingleLLMRequest(
  config: GeminiConfig,
  prompt: string,
  temperature: number,
  options: DispatchOptions,
  retryAttempt: number,
  forceDisableJsonFormat: boolean,
  forceDisableStream: boolean,
): Promise<string> {
  const { apiKey, proxyUrl, baseUrl, provider = "gemini", systemInstruction } = config;
  const effectiveUrl = (baseUrl || proxyUrl || "").trim();
  const isDirectGemini = provider === "gemini" && (!effectiveUrl || effectiveUrl.includes("generativelanguage.googleapis.com"));
  const model = (config.model || "").trim() || (isDirectGemini ? "gemini-2.5-flash" : "gpt-4o");

  const useStream = !forceDisableStream && (options.enableStream ?? true);
  const useJsonMode = !forceDisableJsonFormat && (options.jsonMode ?? true);
  const timeoutMs = options.timeoutMs ?? 120_000;
  const stallTimeoutMs = options.stallTimeoutMs ?? 60_000;

  const controller = new AbortController();
  let abortReasonMessage = "";

  // 1. 绑定总超时定时器与流式空闲超时定时器
  const totalTimerId = setTimeout(() => {
    abortReasonMessage = `大模型请求总耗时超过 ${Math.round(timeoutMs / 1000)} 秒未完成，请检查网络或切换响应更快的模型后重试。`;
    controller.abort(new Error(abortReasonMessage));
  }, timeoutMs);

  let stallTimerId: ReturnType<typeof setTimeout> | null = null;
  const resetStallTimer = () => {
    if (stallTimerId !== null) clearTimeout(stallTimerId);
    stallTimerId = setTimeout(() => {
      abortReasonMessage = `大模型连续 ${Math.round(stallTimeoutMs / 1000)} 秒无新内容输出（疑似网络中断或接口拥堵），请点击重新推导。`;
      controller.abort(new Error(abortReasonMessage));
    }, stallTimeoutMs);
  };
  resetStallTimer();

  // 2. 绑定外部中止信号（确保在 finally 中显式 removeEventListener，杜绝监听器泄漏）
  const externalSignal = options.abortSignal;
  const handleExternalAbort = () => {
    abortReasonMessage =
      externalSignal?.reason instanceof Error
        ? externalSignal.reason.message
        : "用户已手动终止本次推导。";
    controller.abort(new Error(abortReasonMessage));
  };

  if (externalSignal) {
    if (externalSignal.aborted) {
      clearTimeout(totalTimerId);
      if (stallTimerId !== null) clearTimeout(stallTimerId);
      throw new Error("操作已取消。");
    }
    externalSignal.addEventListener("abort", handleExternalAbort, { once: true });
  }

  // 3. 构造协议专属请求 URL、安全请求头与请求载荷
  let requestUrl = "";
  let payload: Record<string, unknown> = {};
  const headers: Record<string, string> = {
    "Content-Type": "application/json",
  };

  if (isDirectGemini) {
    // 安全修复：使用官方 x-goog-api-key 请求头传输密钥，绝不拼接在 URL 查询参数中
    const endpointAction = useStream ? "streamGenerateContent?alt=sse" : "generateContent";
    requestUrl = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:${endpointAction}`;
    if (apiKey) {
      headers["x-goog-api-key"] = apiKey.trim();
    }

    const generationConfig: Record<string, unknown> = {
      temperature,
    };
    if (useJsonMode) {
      generationConfig["responseMimeType"] = "application/json";
      if (options.geminiResponseSchema) {
        generationConfig["responseSchema"] = options.geminiResponseSchema;
      }
    }

    payload = {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig,
      ...(systemInstruction?.trim()
        ? {
            systemInstruction: {
              parts: [{ text: systemInstruction.trim() }],
            },
          }
        : {}),
    };
  } else {
    const fallbackBase =
      provider === "deepseek"
        ? "https://api.deepseek.com/v1"
        : provider === "qwen"
          ? "https://dashscope.aliyuncs.com/compatible-mode/v1"
          : provider === "zhipu"
            ? "https://open.bigmodel.cn/api/paas/v4"
            : "https://api.openai.com/v1";

    requestUrl = resolveChatCompletionsUrl(effectiveUrl || fallbackBase);
    if (apiKey && apiKey.trim()) {
      headers["Authorization"] = `Bearer ${apiKey.trim()}`;
    }
    requestUrl = applyDevCorsProxyIfNeeded(requestUrl, headers);

    const isReasoning = isOpenAIReasoningModel(model);
    const messages = [
      ...(systemInstruction?.trim() ? [{ role: "system", content: systemInstruction.trim() }] : []),
      { role: "user", content: prompt },
    ];

    payload = {
      model,
      messages,
      ...(isReasoning ? {} : { temperature }),
      ...(useStream ? { stream: true } : {}),
      ...(useJsonMode && !isReasoning ? { response_format: { type: "json_object" } } : {}),
    };
  }

  const emitProgress = (
    phase: GenerationPhase,
    message: string,
    receivedChars: number,
    thinkingChars: number,
    estimatedTasks: number,
  ) => {
    options.onProgress?.({
      phase,
      message,
      receivedChars,
      thinkingChars,
      estimatedTasks,
      retryAttempt,
    });
  };

  emitProgress(
    retryAttempt > 0 ? "retrying" : "connecting",
    retryAttempt > 0 ? `正在第 ${retryAttempt} 次自动重试连接模型 (${model})...` : `正在连接模型 (${model}) 并发送考核上下文...`,
    0,
    0,
    0,
  );

  try {
    const response = await fetch(requestUrl, {
      method: "POST",
      headers,
      body: JSON.stringify(payload),
      signal: controller.signal,
    });

    if (!response.ok) {
      const rawErr = await response.text().catch(() => "");
      const safeErr = sanitizeErrorText(rawErr, apiKey);
      const httpError = new Error(`HTTP ${response.status}: ${safeErr || response.statusText || "请求失败"}`) as Error & {
        status?: number;
        rawBody?: string;
      };
      httpError.status = response.status;
      httpError.rawBody = safeErr;
      throw httpError;
    }

    const contentType = (response.headers.get("content-type") || "").toLowerCase();
    const isSseStream = useStream && response.body && (contentType.includes("text/event-stream") || contentType.includes("text/plain"));

    // 4A. SSE 流式逐片解析路径
    if (isSseStream && response.body) {
      const reader = response.body.getReader();
      const decoder = new TextDecoder("utf-8");
      let sseBuffer = "";
      let accumulatedText = "";
      let accumulatedThinking = "";
      let lastReportTime = 0;

      try {
        while (true) {
          const { value, done } = await reader.read();
          if (done) break;
          resetStallTimer();

          sseBuffer += decoder.decode(value, { stream: true });
          const lines = sseBuffer.split(/\r?\n/);
          // 保留最后一行不完整片段供下一 chunk 拼接
          sseBuffer = lines.pop() || "";

          for (const rawLine of lines) {
            const line = rawLine.trim();
            if (!line || line.startsWith(":")) continue;
            if (!line.startsWith("data:")) continue;

            const dataStr = line.slice(5).trim();
            if (!dataStr || dataStr === "[DONE]") continue;

            try {
              const chunk = JSON.parse(dataStr);
              if (isDirectGemini) {
                const { text, thinking } = extractGeminiParts(chunk);
                if (thinking) accumulatedThinking += thinking;
                if (text) accumulatedText += text;
              } else {
                const delta = chunk?.choices?.[0]?.delta;
                const reasoningPiece = delta?.reasoning_content || delta?.reasoning || "";
                const contentPiece = delta?.content || "";
                if (typeof reasoningPiece === "string" && reasoningPiece) {
                  accumulatedThinking += reasoningPiece;
                }
                if (typeof contentPiece === "string" && contentPiece) {
                  accumulatedText += contentPiece;
                }
              }
            } catch {
              // 忽略个别心跳或半截注释行，继续消费后续合法事件
            }
          }

          // 节流刷新前端流式进度（每 120ms 最多一次，避免过度触发 Vue 响应式重渲染）
          const now = Date.now();
          if (now - lastReportTime >= 120) {
            lastReportTime = now;
            const estTasks = estimateTasksFromPartialJson(accumulatedText);
            if (accumulatedText.length === 0 && accumulatedThinking.length > 0) {
              emitProgress(
                "thinking",
                `模型正在深度推理与对齐质量标准库（已思考 ${accumulatedThinking.length} 字）...`,
                0,
                accumulatedThinking.length,
                0,
              );
            } else {
              emitProgress(
                "streaming",
                estTasks > 0
                  ? `正在实时生成绩效内容（已输出 ${accumulatedText.length} 字 · 已成型约 ${estTasks} 项任务）...`
                  : `正在实时接收模型输出（已输出 ${accumulatedText.length} 字）...`,
                accumulatedText.length,
                accumulatedThinking.length,
                estTasks,
              );
            }
          }
        }
      } finally {
        reader.releaseLock();
      }

      // 刷出末尾残留字节
      const tail = decoder.decode();
      if (tail && tail.includes("data:")) {
        const tailData = tail.replace(/^data:\s*/i, "").trim();
        if (tailData && tailData !== "[DONE]") {
          try {
            const chunk = JSON.parse(tailData);
            if (isDirectGemini) {
              accumulatedText += extractGeminiParts(chunk).text;
            } else if (typeof chunk?.choices?.[0]?.delta?.content === "string") {
              accumulatedText += chunk.choices[0].delta.content;
            }
          } catch {
            // 忽略尾段残片
          }
        }
      }

      if (!accumulatedText.trim()) {
        throw new Error("流式响应结束但未收到有效正文内容，请点击重新推导。");
      }

      emitProgress(
        "parsing",
        "内容接收完毕，正在执行 JSON 校验、权重配平与质量自检...",
        accumulatedText.length,
        accumulatedThinking.length,
        estimateTasksFromPartialJson(accumulatedText),
      );
      return accumulatedText;
    }

    // 4B. 非流式普通 JSON 响应路径（兼容不支持 SSE 的中转网关或强制关闭流式时）
    const resData = await response.json();
    let generatedText = "";

    if (isDirectGemini) {
      generatedText = extractGeminiParts(resData).text;
    } else {
      const msg = resData?.choices?.[0]?.message;
      generatedText = typeof msg?.content === "string" ? msg.content : "";
    }

    if (!generatedText.trim()) {
      throw new Error("模型未返回有效的正文内容。");
    }

    emitProgress(
      "parsing",
      "响应接收完毕，正在执行 JSON 校验、权重配平与质量自检...",
      generatedText.length,
      0,
      estimateTasksFromPartialJson(generatedText),
    );
    return generatedText;
  } catch (error: any) {
    if (controller.signal.aborted || error?.name === "AbortError") {
      throw new Error(abortReasonMessage || "请求已中断或超时，请点击重新推导。");
    }
    if (error instanceof Error) {
      error.message = sanitizeErrorText(error.message, apiKey);
    }
    throw error;
  } finally {
    clearTimeout(totalTimerId);
    if (stallTimerId !== null) clearTimeout(stallTimerId);
    if (externalSignal) {
      externalSignal.removeEventListener("abort", handleExternalAbort);
    }
  }
}

/**
 * 统一调度不同大模型协议请求，内置：
 * - `response_format` / `responseSchema` / `stream` 400 不兼容自动无感降级；
 * - 429 限流 / 502 / 503 / 504 临时故障指数退避自动重试。
 *
 * @param config AI 配置参数
 * @param prompt 提交给模型的最终提示词
 * @param temperature 生成多样性/确定性温度系数
 * @param options 调用选项（超时、流式进度、Schema、重试与中止信号）
 * @returns Promise<string> 模型返回的文本内容
 */
export async function dispatchLLMRequest(
  config: GeminiConfig,
  prompt: string,
  temperature = 0.35,
  options: DispatchOptions = {},
): Promise<string> {
  const maxRetries = options.maxRetries ?? 2;
  let forceDisableJsonFormat = false;
  let forceDisableStream = false;

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return await executeSingleLLMRequest(
        config,
        prompt,
        temperature,
        options,
        attempt,
        forceDisableJsonFormat,
        forceDisableStream,
      );
    } catch (err: any) {
      // 用户主动取消绝不重试
      if (options.abortSignal?.aborted) {
        throw err;
      }

      const status: number | undefined = err?.status;
      const errMsg = String(err?.message || "");

      // 场景 1：部分第三方中转或旧模型不支持 response_format / responseSchema 返回 400 -> 自动降级重发一次
      if (
        status === 400 &&
        !forceDisableJsonFormat &&
        /response_format|json_object|responseSchema|response_schema|schema/i.test(errMsg)
      ) {
        console.warn("目标端点不支持结构化 JSON 参数，自动降级为纯 Prompt JSON 模式重试。");
        forceDisableJsonFormat = true;
        continue;
      }

      // 场景 2：部分特殊网关不支持流式 SSE -> 自动降级为非流式重试
      if (
        (status === 400 || status === 406) &&
        !forceDisableStream &&
        /stream|event-stream|sse/i.test(errMsg)
      ) {
        console.warn("目标端点不支持 SSE 流式模式，自动降级为普通 JSON 响应模式重试。");
        forceDisableStream = true;
        continue;
      }

      // 场景 3：429 限流 / 5xx 临时服务异常 / 网络瞬间抖动 -> 指数退避重试
      const isTransientStatus = status === 429 || status === 500 || status === 502 || status === 503 || status === 504;
      const isNetworkGlitch = !status && /Failed to fetch|NetworkError|network|ECONNRESET|timeout/i.test(errMsg);

      if (attempt < maxRetries && (isTransientStatus || isNetworkGlitch)) {
        const delayMs = Math.min(4000, 1000 * Math.pow(2, attempt));
        options.onProgress?.({
          phase: "retrying",
          message: `接口繁忙（${status || "网络波动"}），${(delayMs / 1000).toFixed(0)} 秒后自动发起第 ${attempt + 1} 次重试...`,
          receivedChars: 0,
          thinkingChars: 0,
          estimatedTasks: 0,
          retryAttempt: attempt + 1,
        });
        await sleepWithAbort(delayMs, options.abortSignal);
        continue;
      }

      throw err;
    }
  }

  throw new Error("大模型调用重试次数已耗尽，请检查网络或 API 配额后重试。");
}

/**
 * 依据大模型提供商规范自适应拉取可用模型列表（Gemini 改用 x-goog-api-key 安全头）。
 *
 * @param config AI 配置参数
 * @returns Promise<string[]> 可用模型列表
 */
export async function fetchAvailableModels(config: GeminiConfig): Promise<string[]> {
  const { apiKey, proxyUrl, baseUrl, provider = "gemini" } = config;
  const effectiveUrl = (baseUrl || proxyUrl || "").trim();
  const isDirectGemini = provider === "gemini" && (!effectiveUrl || effectiveUrl.includes("generativelanguage.googleapis.com"));

  let targetUrl = "";
  const headers: Record<string, string> = {
    "Content-Type": "application/json",
  };

  if (isDirectGemini) {
    // 安全修复：通过请求头而非 URL 参数携带 Gemini Key
    targetUrl = "https://generativelanguage.googleapis.com/v1beta/models";
    if (apiKey && apiKey.trim()) {
      headers["x-goog-api-key"] = apiKey.trim();
    }
  } else {
    const fallbackBase =
      provider === "deepseek"
        ? "https://api.deepseek.com/v1"
        : provider === "qwen"
          ? "https://dashscope.aliyuncs.com/compatible-mode/v1"
          : provider === "zhipu"
            ? "https://open.bigmodel.cn/api/paas/v4"
            : "https://api.openai.com/v1";

    targetUrl = resolveModelsUrl(effectiveUrl || fallbackBase);
    if (apiKey && apiKey.trim()) {
      headers["Authorization"] = `Bearer ${apiKey.trim()}`;
    }
    targetUrl = applyDevCorsProxyIfNeeded(targetUrl, headers);
  }

  const response = await fetch(targetUrl, {
    method: "GET",
    headers,
  });

  if (!response.ok) {
    const errText = sanitizeErrorText(await response.text().catch(() => ""), apiKey);
    throw new Error(`HTTP 异常 ${response.status}: ${errText || "未知错误"}`);
  }

  const resData = await response.json();
  let models: string[] = [];

  if (isDirectGemini) {
    if (resData && Array.isArray(resData.models)) {
      models = resData.models
        .map((m: { name?: string }) => (m.name ? m.name.replace(/^models\//, "") : ""))
        .filter((id: string) => id && (id.startsWith("gemini-") || id.startsWith("learn-")))
        .sort();
    } else {
      throw new Error("返回的 JSON 结构不符合 Gemini 官方 models 列表格式。");
    }
  } else {
    if (resData && Array.isArray(resData.data)) {
      models = resData.data
        .map((m: { id?: unknown }) => m.id)
        .filter((id: unknown): id is string => typeof id === "string")
        .sort();
    } else if (resData && Array.isArray(resData.models)) {
      models = resData.models
        .map((m: { id?: unknown; name?: unknown }) => m.id || m.name)
        .filter((id: unknown): id is string => typeof id === "string")
        .sort();
    } else {
      throw new Error("返回的响应结构中缺少 data 或 models 数组。");
    }
  }

  if (models.length === 0) {
    throw new Error("未能在返回列表中解析出任何合法的模型标识符。");
  }

  return models;
}
