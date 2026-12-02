/**
 * @fileoverview 正式员工绩效智能生成编排 Composable。
 * 统一管理：
 * - Excel 模板加载与自定义模板切换；
 * - 上月绩效 Excel 导入及全部 7 项头部信息（公司、被考核人、部门、岗位、考核人、考核人部门、考核人职位）自动回填；
 * - 单人流式生成、全部员工批量生成、单行 AI 局部润色、单行快捷套用标准库、一键智能配平权重；
 * - 非破坏性版本快照与一键撤销（取消或失败时绝不丢失原有任务）；
 * - 实时内容质量自检报告计算与 Excel 二进制缓存同步。
 * 遵循 Vue 3 最佳实践与 Google TypeScript 编码标准，包含详细中文注释。
 */

import { computed, onMounted, onUnmounted, reactive, readonly, shallowRef } from "vue";
import {
  addFormalEmployee,
  DEFAULT_TEMPLATE_NAME,
  DEFAULT_TEMPLATE_PATH,
  excelTemplate,
  formalEmployees,
  geminiConfig,
  hasValidAICredentials,
  performanceMonth,
  qualityStandards,
  removeFormalEmployee,
  resetFormalGenerationStatus,
  type FormalEmployeeRow,
} from "../store";
import {
  downloadExcelFile,
  readPerformanceFromExcel,
  writePerformanceToTemplate,
  type PerformanceTask,
  type QualityStandardItem,
} from "../utils/excelHelper";
import {
  auditFormalTasks,
  generateFormalPerformance,
  rebalanceTaskWeights,
  refineSingleFormalTask,
  resolveTypeByLevel,
  type FormalGenerationPreferences,
  type GenerationProgress,
} from "../utils/geminiHelper";
import { parseTargetMonthParts } from "../utils/generation/promptBuilder";
import { normalizeMultilineClauses } from "../utils/generation/taskNormalizer";

/** 每位员工保留的最大历史快照版本数 */
const MAX_HISTORY_SNAPSHOTS = 5;

/**
 * 深拷贝任务数组，用于生成前快照备份与撤销恢复。
 *
 * @param tasks 原任务列表
 * @returns 独立副本
 */
function cloneTasks(tasks: PerformanceTask[]): PerformanceTask[] {
  return tasks.map((t) => ({ ...t }));
}

/**
 * 正式员工绩效生成核心逻辑编排 Composable。
 */
export function useFormalGeneration() {
  // 当前选中的员工 ID
  const activeEmpId = shallowRef<string | null>(null);
  // 批量生成状态与提示文本
  const isGeneratingBatch = shallowRef(false);
  const batchProgressText = shallowRef("");
  // 模板加载状态文案
  const templateLoadingStatus = shallowRef("");
  // 生成耗时计时器（秒）
  const generatingElapsedSeconds = shallowRef(0);
  // 正在局部 AI 润色的任务行下标（-1 表示空闲）
  const refiningTaskIndex = shallowRef<number>(-1);
  // 局部润色或导入操作提示错误
  const operationNotice = shallowRef("");

  // 流式实时进度对象
  const liveProgress = reactive<GenerationProgress>({
    phase: "connecting",
    message: "",
    receivedChars: 0,
    thinkingChars: 0,
    estimatedTasks: 0,
    retryAttempt: 0,
  });

  // 本次生成的用户偏好配置（量化严格度、市场侧扣分项策略、额外指令）
  const generationPreferences = reactive<FormalGenerationPreferences>({
    strictness: "balanced",
    marketTaskMode: "auto",
    extraInstruction: "",
  });

  // 内部中止控制器与计时器句柄
  let activeAbortController: AbortController | null = null;
  let elapsedTimerId: ReturnType<typeof setInterval> | null = null;
  // 记录进入生成前的任务快照，用于取消或报错时无损恢复
  let preGenerationTasksBackup: PerformanceTask[] | null = null;
  let preGenerationStatusBackup: FormalEmployeeRow["status"] = "idle";

  /** 当前选中的员工对象 */
  const activeEmployee = computed<FormalEmployeeRow | null>(() => {
    return formalEmployees.value.find((emp) => emp.id === activeEmpId.value) || null;
  });

  /** 全局基础前置校验错误 */
  const validationError = computed<string>(() => {
    if (!excelTemplate.buffer) {
      return "未加载 Excel 模板，请确保 public 下存在模板或上传新模板。";
    }
    if (!hasValidAICredentials(geminiConfig)) {
      return geminiConfig.provider === "custom"
        ? "自定义模型请先在上方系统设置中填写有效的接口基础地址 (Base URL)。"
        : "请先在上方系统设置中填写 API Key。";
    }
    if (formalEmployees.value.length === 0) {
      return "请至少添加一名正式员工。";
    }
    return "";
  });

  /** 当前员工的实时质量自检报告（含五项红线 + 主观词 + 条数对齐 + 脏日期检查） */
  const activeAuditReport = computed(() => {
    const emp = activeEmployee.value;
    if (!emp || emp.tasks.length === 0) {
      return null;
    }
    return auditFormalTasks(emp.tasks, emp.thisMonthWorkContent, performanceMonth.value, qualityStandards.value);
  });

  /** 当前员工是否存在可撤销的历史版本 */
  const canUndoActive = computed<boolean>(() => {
    const emp = activeEmployee.value;
    return Boolean(emp && emp.taskHistory && emp.taskHistory.length > 0);
  });

  /** 已成功生成的正式员工数量 */
  const successEmployeeCount = computed<number>(() => {
    return formalEmployees.value.filter((e) => e.status === "success" && e.tasks.length > 0).length;
  });

  /** 尚未成功生成（待处理或失败）的员工数量 */
  const pendingEmployeeCount = computed<number>(() => {
    return formalEmployees.value.filter((e) => e.status !== "success" || e.tasks.length === 0).length;
  });

  /**
   * 将当前任务压入员工历史版本栈，支持后续一键撤销恢复。
   */
  function pushTaskSnapshot(emp: FormalEmployeeRow): void {
    if (!emp.tasks || emp.tasks.length === 0) return;
    if (!emp.taskHistory) {
      emp.taskHistory = [];
    }
    emp.taskHistory.push(cloneTasks(emp.tasks));
    if (emp.taskHistory.length > MAX_HISTORY_SNAPSHOTS) {
      emp.taskHistory.shift();
    }
  }

  /**
   * 重置实时流式进度展示数据。
   */
  function resetLiveProgress(): void {
    liveProgress.phase = "connecting";
    liveProgress.message = "";
    liveProgress.receivedChars = 0;
    liveProgress.thinkingChars = 0;
    liveProgress.estimatedTasks = 0;
    liveProgress.retryAttempt = 0;
  }

  /**
   * 停止计时器。
   */
  function stopElapsedTimer(): void {
    if (elapsedTimerId !== null) {
      clearInterval(elapsedTimerId);
      elapsedTimerId = null;
    }
  }

  /**
   * 启动秒表计时器。
   */
  function startElapsedTimer(): void {
    stopElapsedTimer();
    generatingElapsedSeconds.value = 0;
    elapsedTimerId = setInterval(() => {
      generatingElapsedSeconds.value += 1;
    }, 1000);
  }

  /**
   * 重算并更新某位员工导出的 Excel 二进制缓存。
   */
  async function updateExcelBuffer(emp: FormalEmployeeRow): Promise<boolean> {
    if (!excelTemplate.buffer || emp.tasks.length === 0) return false;

    try {
      const buffer = await writePerformanceToTemplate(
        excelTemplate.buffer,
        emp.name,
        emp.position,
        emp.tasks,
        performanceMonth.value,
        {
          company: emp.company,
          department: emp.department,
          evaluator: emp.evaluator,
          evaluatorDepartment: emp.evaluatorDepartment,
          evaluatorPosition: emp.evaluatorPosition,
        },
      );
      emp.outputBuffer = buffer;
      emp.fileName = `绩效计划表_${emp.name || "员工"}_${emp.position || "岗位"}_${performanceMonth.value}.xlsx`;
      return true;
    } catch (e: any) {
      console.error("回写 Excel 缓存失败:", e);
      emp.errorMessage = `回写 Excel 失败: ${e?.message || "未知错误"}`;
      emp.status = "error";
      return false;
    }
  }

  /**
   * 组件初始化时自动加载预置模板，并确保至少存在一位员工。
   */
  async function initializeWorkspace(): Promise<void> {
    if (!excelTemplate.buffer) {
      templateLoadingStatus.value = `正在自动加载预置绩效模板 (${DEFAULT_TEMPLATE_NAME})...`;
      try {
        const response = await fetch(DEFAULT_TEMPLATE_PATH);
        if (response.ok) {
          excelTemplate.buffer = await response.arrayBuffer();
          excelTemplate.fileName = DEFAULT_TEMPLATE_NAME;
          excelTemplate.isCustom = false;
          templateLoadingStatus.value = `已载入预置模板: ${DEFAULT_TEMPLATE_NAME}`;
        } else {
          templateLoadingStatus.value = "未找到预置绩效模板，请手动上传模板文件。";
        }
      } catch (e) {
        console.error("加载预置模板失败:", e);
        templateLoadingStatus.value = "加载预置模板失败，请手动上传。";
      }
    } else {
      templateLoadingStatus.value = `已载入模板: ${excelTemplate.fileName}`;
    }

    if (formalEmployees.value.length === 0) {
      addFormalEmployee();
    }

    if (formalEmployees.value.length > 0 && !activeEmpId.value) {
      activeEmpId.value = formalEmployees.value[0].id;
    }

    // 页面刷新后为已持久化但尚未重建二进制缓存的成功员工自动补建导出 buffer
    for (const emp of formalEmployees.value) {
      if (emp.status === "success" && emp.tasks.length > 0 && !emp.outputBuffer) {
        void updateExcelBuffer(emp);
      }
    }
  }

  /**
   * 替换上传自定义 Excel 绩效模板。
   */
  async function handleTemplateUpload(file: File): Promise<void> {
    try {
      const arrayBuffer = await file.arrayBuffer();
      excelTemplate.fileName = file.name;
      excelTemplate.buffer = arrayBuffer;
      excelTemplate.isCustom = true;
      templateLoadingStatus.value = `已载入自定义模板: ${file.name}`;

      for (const emp of formalEmployees.value) {
        if (emp.status === "success" && emp.tasks.length > 0) {
          await updateExcelBuffer(emp);
        }
      }
    } catch (error) {
      console.error("解析模板失败:", error);
      templateLoadingStatus.value = "自定义模板载入失败，请检查文件。";
    }
  }

  /**
   * 导入上月绩效 Excel，自动智能识别并回填全部 7 项头部信息（公司、被考核人、部门、职位/岗位、考核人、考核人部门、考核人职位）与历史任务。
   */
  async function importLastMonthExcel(file: File, emp: FormalEmployeeRow): Promise<void> {
    operationNotice.value = "";
    try {
      const data = await readPerformanceFromExcel(file);

      // 自动全量回填头部信息（仅用非空解析值覆盖，确保字段准确同步）
      if (data.company) emp.company = data.company;
      if (data.name) emp.name = data.name;
      if (data.department) emp.department = data.department;
      if (data.position) emp.position = data.position;
      if (data.evaluator) emp.evaluator = data.evaluator;
      if (data.evaluatorDepartment) {
        emp.evaluatorDepartment = data.evaluatorDepartment;
      } else if (data.department) {
        // 若上月表未单独填写考核人部门，默认与被考核人所属部门保持一致，避免残留旧默认值
        emp.evaluatorDepartment = data.department;
      }
      if (data.evaluatorPosition) emp.evaluatorPosition = data.evaluatorPosition;

      // 组装历史绩效文本供 AI 上下文参考
      const taskSummary = data.tasks
        .map((t: PerformanceTask, idx: number) => {
          const weightStr = typeof t.weight === "number" ? `${Math.round(t.weight * 100)}%` : t.weight || "扣分项";
          return `【任务 ${idx + 1}】
- 类型: ${t.type} (${t.level}) | 权重: ${weightStr} | 板块: ${t.category}
- 任务描述: ${t.description}
- 时间目标: ${t.time_target} | 数量目标: ${t.count_target}
- 质量目标: ${t.quality_target}
- 时间标准: ${t.time_standard} | 数量标准: ${t.count_standard}
- 质量标准: ${t.quality_standard}`;
        })
        .join("\n\n");

      emp.lastMonthPerformance = `[已解析自上月绩效 Excel] ${file.name}（工作表：${data.sourceSheetName || "默认"}）
所属公司：${data.company || emp.company || "无"} | 所属部门：${data.department || emp.department || "无"}
被考核人：${data.name || emp.name || "无"} | 岗位/职位：${data.position || emp.position || "无"}
考核人：${data.evaluator || emp.evaluator || "无"} | 考核人部门：${data.evaluatorDepartment || emp.evaluatorDepartment || "无"} | 考核人职位：${data.evaluatorPosition || emp.evaluatorPosition || "无"}

上月考核项回顾（共 ${data.tasks.length} 项）：
${taskSummary || "未检测到历史任务行"}`;

      const fieldsDesc =
        data.extractedHeaderFields && data.extractedHeaderFields.length > 0
          ? data.extractedHeaderFields.join("、")
          : "未在表头检测到可回填字段";

      emp.lastImportSummary = `已从《${file.name}》(${data.sourceSheetName || "工作表"}) 自动回填：${fieldsDesc}，同步 ${data.tasks.length} 条历史任务。`;

      // 若该员工已有生成好的任务，立即刷新导出的 Excel 二进制缓存以写入最新头部信息
      if (emp.status === "success" && emp.tasks.length > 0) {
        await updateExcelBuffer(emp);
      }
    } catch (error: any) {
      console.error("解析上月绩效 Excel 失败:", error);
      operationNotice.value = `导入上月绩效失败：${error?.message || "文件格式错误"}`;
    }
  }

  /**
   * 单个员工绩效智能生成（流式进度 + 非破坏性版本保护 + 超时重试）。
   */
  async function generateSingle(emp: FormalEmployeeRow): Promise<boolean> {
    if (!hasValidAICredentials(geminiConfig)) return false;
    operationNotice.value = "";

    // 若有在途请求先行中断
    if (activeAbortController) {
      activeAbortController.abort(new Error("已重新发起推导，终止前序请求。"));
      activeAbortController = null;
    }

    activeAbortController = new AbortController();
    const currentSignal = activeAbortController.signal;

    // 关键保护：不清空原有任务，先备份至内存变量；成功后才原子替换并压入历史栈
    preGenerationTasksBackup = emp.tasks.length > 0 ? cloneTasks(emp.tasks) : null;
    preGenerationStatusBackup = emp.status;

    resetLiveProgress();
    startElapsedTimer();

    emp.status = "generating";
    emp.errorMessage = undefined;

    try {
      const result = await generateFormalPerformance(
        {
          provider: geminiConfig.provider,
          apiKey: geminiConfig.apiKey,
          baseUrl: geminiConfig.baseUrl,
          proxyUrl: geminiConfig.proxyUrl,
          model: geminiConfig.model,
          systemInstruction: geminiConfig.systemInstruction,
        },
        emp.name,
        emp.position,
        emp.lastMonthPerformance,
        emp.thisMonthWorkContent,
        performanceMonth.value,
        qualityStandards.value,
        {
          timeoutMs: 120_000,
          stallTimeoutMs: 60_000,
          abortSignal: currentSignal,
          enableStream: true,
          onProgress: (p) => {
            liveProgress.phase = p.phase;
            liveProgress.message = p.message;
            liveProgress.receivedChars = p.receivedChars;
            liveProgress.thinkingChars = p.thinkingChars;
            liveProgress.estimatedTasks = p.estimatedTasks;
            liveProgress.retryAttempt = p.retryAttempt;
          },
        },
        {
          strictness: generationPreferences.strictness,
          marketTaskMode: generationPreferences.marketTaskMode,
          extraInstruction: generationPreferences.extraInstruction,
        },
      );

      if (result.success) {
        // 先将旧版本压入历史栈以便一键撤销
        if (preGenerationTasksBackup && preGenerationTasksBackup.length > 0) {
          if (!emp.taskHistory) emp.taskHistory = [];
          emp.taskHistory.push(preGenerationTasksBackup);
          if (emp.taskHistory.length > MAX_HISTORY_SNAPSHOTS) {
            emp.taskHistory.shift();
          }
        }

        emp.tasks = result.tasks;
        // 仅在原姓名/岗位为空时采纳 AI 回传，绝不覆盖用户手动输入或导入回填的头部信息
        if (!emp.name.trim() && result.name) emp.name = result.name;
        if (!emp.position.trim() && result.position) emp.position = result.position;

        const wrote = await updateExcelBuffer(emp);
        if (wrote) {
          emp.status = "success";
          return true;
        }
        return false;
      }

      // 若本次失败且存在旧版本任务，保留旧任务但标记错误提示以便用户排查或重试
      emp.errorMessage = result.message || "推导失败，请点击重新推导。";
      emp.status = "error";
      return false;
    } catch (err: any) {
      console.error("生成异常:", err);
      emp.errorMessage = err?.message || "大模型响应超时或网络异常，请点击重新推导。";
      emp.status = "error";
      return false;
    } finally {
      stopElapsedTimer();
      activeAbortController = null;
      preGenerationTasksBackup = null;
    }
  }

  /**
   * 取消当前正在进行的推导（无损恢复原有旧任务与状态）。
   */
  function cancelGeneration(emp: FormalEmployeeRow): void {
    if (activeAbortController) {
      activeAbortController.abort(new Error("用户已手动取消本次推导。"));
      activeAbortController = null;
    }
    stopElapsedTimer();
    generatingElapsedSeconds.value = 0;
    resetLiveProgress();

    if (preGenerationTasksBackup && preGenerationTasksBackup.length > 0) {
      emp.tasks = preGenerationTasksBackup;
      emp.status = preGenerationStatusBackup === "success" ? "success" : "idle";
      emp.errorMessage = undefined;
      operationNotice.value = "已取消本次推导，并完整保留了上一版绩效计划表。";
    } else {
      emp.status = emp.tasks.length > 0 ? "success" : "idle";
      emp.errorMessage = "已取消本次推导，您可以调整工作内容或偏好设置后重新开始。";
    }
    preGenerationTasksBackup = null;
  }

  /**
   * 中断当前请求并立即重新发起推导。
   */
  function cancelAndRetry(emp: FormalEmployeeRow): void {
    cancelGeneration(emp);
    void generateSingle(emp);
  }

  /**
   * 批量一键推导所有尚未成功生成的正式员工（串行执行以防 API 并发限流，支持随时中止）。
   */
  async function generateAllPending(regenerateAll = false): Promise<void> {
    if (validationError.value || isGeneratingBatch.value) return;

    const targets = regenerateAll
      ? [...formalEmployees.value]
      : formalEmployees.value.filter((emp) => emp.status !== "success" || emp.tasks.length === 0);

    if (targets.length === 0) return;

    isGeneratingBatch.value = true;
    operationNotice.value = "";

    try {
      for (let i = 0; i < targets.length; i++) {
        if (!isGeneratingBatch.value) break;
        const emp = targets[i];
        activeEmpId.value = emp.id;
        batchProgressText.value = `批量推导进度 (${i + 1}/${targets.length})：正在生成「${emp.name || "未命名"}」...`;
        await generateSingle(emp);
      }
    } finally {
      isGeneratingBatch.value = false;
      batchProgressText.value = "";
    }
  }

  /**
   * 立即停止批量生成并中断当前在途 HTTP 请求。
   */
  function stopBatchGeneration(): void {
    isGeneratingBatch.value = false;
    batchProgressText.value = "";
    if (activeEmployee.value && activeEmployee.value.status === "generating") {
      cancelGeneration(activeEmployee.value);
    } else if (activeAbortController) {
      activeAbortController.abort(new Error("用户已手动终止批量推导。"));
      activeAbortController = null;
    }
  }

  /**
   * 对指定员工的某一行任务执行单行 AI 局部润色 / 定向重写（不影响同表其他行）。
   */
  async function refineSingleTask(
    emp: FormalEmployeeRow,
    taskIndex: number,
    userInstruction: string,
  ): Promise<boolean> {
    if (!hasValidAICredentials(geminiConfig)) return false;
    const targetTask = emp.tasks[taskIndex];
    if (!targetTask) return false;

    operationNotice.value = "";
    refiningTaskIndex.value = taskIndex;

    const siblingTasks = emp.tasks.filter((_, idx) => idx !== taskIndex);
    const controller = new AbortController();
    activeAbortController = controller;

    try {
      const res = await refineSingleFormalTask(
        {
          provider: geminiConfig.provider,
          apiKey: geminiConfig.apiKey,
          baseUrl: geminiConfig.baseUrl,
          proxyUrl: geminiConfig.proxyUrl,
          model: geminiConfig.model,
          systemInstruction: geminiConfig.systemInstruction,
        },
        {
          employeeName: emp.name,
          position: emp.position,
          targetMonth: performanceMonth.value,
          currentTask: targetTask,
          siblingTasks,
          lastMonthPerformance: emp.lastMonthPerformance,
          userInstruction,
          standards: qualityStandards.value,
          strictness: generationPreferences.strictness,
        },
        { abortSignal: controller.signal },
      );

      if (res.success && res.task) {
        pushTaskSnapshot(emp);
        emp.tasks[taskIndex] = res.task;
        await updateExcelBuffer(emp);
        return true;
      }

      operationNotice.value = `第 ${taskIndex + 1} 行 AI 润色失败：${res.message || "请重试"}`;
      return false;
    } catch (err: any) {
      operationNotice.value = `第 ${taskIndex + 1} 行 AI 润色异常：${err?.message || "网络异常"}`;
      return false;
    } finally {
      refiningTaskIndex.value = -1;
      if (activeAbortController === controller) {
        activeAbortController = null;
      }
    }
  }

  /**
   * 为指定任务行一键套用质量标准库条目（并自动替换其中的历史日期如 8月27日 为当月合理日期）。
   */
  async function applyStandardToTask(
    emp: FormalEmployeeRow,
    taskIndex: number,
    standard: QualityStandardItem,
  ): Promise<void> {
    const task = emp.tasks[taskIndex];
    if (!task) return;

    pushTaskSnapshot(emp);
    const { month, lastDay } = parseTargetMonthParts(performanceMonth.value);
    const bugCutoffDay = Math.max(25, lastDay - 3);

    // 自动替换标准库范例中的历史旧日期，避免跨月脏数据
    const adaptText = (txt: string) =>
      normalizeMultilineClauses(txt)
        .replace(/8月27日/g, `${month}月${bugCutoffDay}日`)
        .replace(/截止30日/g, `截止${month}月${lastDay}日`);

    task.quality_target = adaptText(standard.qualityTarget);
    task.quality_standard = adaptText(standard.qualityStandard);
    task.matched_standard = standard.categoryType;
    task.quality_source = "standard_library";

    await updateExcelBuffer(emp);
  }

  /**
   * 一键智能配平当前员工的所有常规任务权重至严格 100% 且满足 5 项合规规则。
   */
  async function autoBalanceWeights(emp: FormalEmployeeRow): Promise<void> {
    if (emp.tasks.length === 0) return;
    pushTaskSnapshot(emp);
    rebalanceTaskWeights(emp.tasks);
    await updateExcelBuffer(emp);
  }

  /**
   * 一键撤销回上一版本任务快照。
   */
  async function undoLastTasks(emp: FormalEmployeeRow): Promise<void> {
    if (!emp.taskHistory || emp.taskHistory.length === 0) return;
    const prev = emp.taskHistory.pop();
    if (prev) {
      emp.tasks = prev;
      emp.status = "success";
      emp.errorMessage = undefined;
      await updateExcelBuffer(emp);
    }
  }

  /**
   * 当用户手动修改某行指标等级时，自动同步对应指标类型（核心/重要 -> KPI，常规/辅助 -> CPI）。
   */
  function handleTaskLevelChange(emp: FormalEmployeeRow, taskIndex: number): void {
    const task = emp.tasks[taskIndex];
    if (!task) return;
    task.type = resolveTypeByLevel(task.level);
    void updateExcelBuffer(emp);
  }

  /**
   * 手动新增一条规范化量化任务行。
   */
  function addTaskRow(emp: FormalEmployeeRow): void {
    const { year, month, lastDay } = parseTargetMonthParts(performanceMonth.value);
    pushTaskSnapshot(emp);
    emp.tasks.push({
      type: "CPI",
      level: "常规执行任务",
      weight: 0.15,
      category: "系统开发",
      description: "新增考核工作任务",
      time_target: `${year}年${month}月${lastDay}日`,
      count_target: "/",
      quality_target: "1.严格依照需求方案完成交付，核心功能遗漏项为0\n2.上线后不引发既有功能异常，内外部满意度100%",
      time_standard: "每延迟1天扣2分，累计逾期3天及以上该项不得分",
      count_standard: "/",
      quality_standard: "1.每遗漏一个核心功能扣5分，累计2个及以上不得分\n2.投诉扣分标准详见《客户/业务部门投诉衡量标准》",
    });
    void updateExcelBuffer(emp);
  }

  /**
   * 手动删除指定任务行。
   */
  function removeTaskRow(emp: FormalEmployeeRow, index: number): void {
    pushTaskSnapshot(emp);
    emp.tasks.splice(index, 1);
    void updateExcelBuffer(emp);
  }

  function selectEmployee(id: string): void {
    activeEmpId.value = id;
    operationNotice.value = "";
  }

  function handleAddEmployee(): void {
    addFormalEmployee();
    if (formalEmployees.value.length > 0) {
      activeEmpId.value = formalEmployees.value[formalEmployees.value.length - 1].id;
    }
  }

  function handleRemoveActiveEmployee(): void {
    if (!activeEmpId.value) return;
    const currentId = activeEmpId.value;
    const index = formalEmployees.value.findIndex((emp) => emp.id === currentId);
    removeFormalEmployee(currentId);
    if (formalEmployees.value.length > 0) {
      const nextIndex = Math.max(0, index - 1);
      activeEmpId.value = formalEmployees.value[nextIndex].id;
    } else {
      activeEmpId.value = null;
    }
  }

  async function downloadSingle(emp: FormalEmployeeRow): Promise<void> {
    if (!emp.outputBuffer && emp.tasks.length > 0) {
      await updateExcelBuffer(emp);
    }
    if (!emp.outputBuffer || !emp.fileName) return;
    downloadExcelFile(emp.outputBuffer, emp.fileName);
  }

  async function downloadAll(): Promise<void> {
    const successRows = formalEmployees.value.filter((emp) => emp.status === "success" && emp.tasks.length > 0);
    for (let i = 0; i < successRows.length; i++) {
      const emp = successRows[i];
      if (!emp.outputBuffer) {
        await updateExcelBuffer(emp);
      }
      setTimeout(() => {
        if (emp.outputBuffer && emp.fileName) {
          downloadExcelFile(emp.outputBuffer, emp.fileName);
        }
      }, i * 200);
    }
  }

  function resetAllStatuses(): void {
    resetFormalGenerationStatus();
    operationNotice.value = "";
  }

  onMounted(() => {
    void initializeWorkspace();
  });

  onUnmounted(() => {
    stopElapsedTimer();
    if (activeAbortController) {
      activeAbortController.abort(new Error("组件已卸载，终止在途请求。"));
      activeAbortController = null;
    }
  });

  return {
    // 响应式状态
    activeEmpId: readonly(activeEmpId),
    activeEmployee,
    isGeneratingBatch: readonly(isGeneratingBatch),
    batchProgressText: readonly(batchProgressText),
    templateLoadingStatus: readonly(templateLoadingStatus),
    generatingElapsedSeconds: readonly(generatingElapsedSeconds),
    refiningTaskIndex: readonly(refiningTaskIndex),
    operationNotice: readonly(operationNotice),
    liveProgress: readonly(liveProgress),
    generationPreferences,
    validationError,
    activeAuditReport,
    canUndoActive,
    successEmployeeCount,
    pendingEmployeeCount,
    // 显式动作方法
    selectEmployee,
    handleAddEmployee,
    handleRemoveActiveEmployee,
    handleTemplateUpload,
    importLastMonthExcel,
    updateExcelBuffer,
    generateSingle,
    cancelGeneration,
    cancelAndRetry,
    generateAllPending,
    stopBatchGeneration,
    refineSingleTask,
    applyStandardToTask,
    autoBalanceWeights,
    undoLastTasks,
    handleTaskLevelChange,
    addTaskRow,
    removeTaskRow,
    downloadSingle,
    downloadAll,
    resetAllStatuses,
  };
}
