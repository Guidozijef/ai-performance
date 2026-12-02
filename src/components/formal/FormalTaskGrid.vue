<script setup lang="ts">
/**
 * @fileoverview 正式员工绩效计划书大屏预览与编辑网格组件。
 * 职责：
 * 1. 展示 SSE 流式生成实时进度（阶段、思考字数、输出字数、已成型任务数、耗时）；
 * 2. 展示实时内容质量自检报告（合规总分、5 项硬规则红线、主观词与条数对齐建议）；
 * 3. 提供仿 Excel 满宽单元格编辑、等级与类型联动、一键智能配平权重、历史版本撤销；
 * 4. 提供单行 AI 局部润色/定向重生成弹窗与单行快捷套用企业质量标准库弹窗。
 * 遵循 Vue 3 最佳实践（Props Down / Events Up、shallowRef、computed 派生）与 Google TS 编码标准。
 */

import { computed, onMounted, onUnmounted, shallowRef, watch } from "vue";
import type { FormalEmployeeRow } from "../../store";
import type { PerformanceTask, QualityStandardItem } from "../../utils/excelHelper";
import {
  annotateStandards,
  getNormalTasksTotalWeight,
  rankStandardsForDescription,
  type GenerationProgress,
  type QualityAuditReport,
} from "../../utils/geminiHelper";
import {
  AlertTriangle,
  BookOpenCheck,
  CheckCircle2,
  Download,
  Maximize2,
  Minimize2,
  Plus,
  RefreshCw,
  Scale,
  Search,
  Sparkles,
  Trash2,
  Undo2,
  Wand2,
  X,
  XCircle,
} from "lucide-vue-next";

/** 可编辑的任务字段键名联合类型 */
export type EditableTaskField =
  | "type"
  | "level"
  | "weight"
  | "category"
  | "description"
  | "time_target"
  | "count_target"
  | "quality_target"
  | "time_standard"
  | "count_standard"
  | "quality_standard";

interface Props {
  /** 当前员工对象 */
  employee: FormalEmployeeRow;
  /** 当前生效的企业质量标准库 */
  standards: QualityStandardItem[];
  /** 实时质量自检报告 */
  auditReport: QualityAuditReport | null;
  /** 流式生成实时进度 */
  liveProgress: Readonly<GenerationProgress>;
  /** 生成已等待秒数 */
  elapsedSeconds: number;
  /** 正在单行润色的任务行下标（-1 表示无） */
  refiningTaskIndex: number;
  /** 是否存在可撤销的历史版本 */
  canUndo: boolean;
  /** 是否允许调用 AI（已配置有效凭据） */
  canGenerate: boolean;
  /** 是否正在批量生成 */
  isBatchGenerating: boolean;
}

interface Emits {
  updateTaskField: [index: number, field: EditableTaskField, value: string];
  levelChange: [index: number, newLevel: string];
  commitCellChange: [];
  addTask: [];
  removeTask: [index: number];
  autoBalance: [];
  undo: [];
  refineTask: [index: number, instruction: string];
  applyStandard: [index: number, standard: QualityStandardItem];
  download: [];
  cancel: [];
  cancelAndRetry: [];
  retryGenerate: [];
}

const props = defineProps<Props>();
const emit = defineEmits<Emits>();

// 单行 AI 局部润色弹窗状态（原始值使用 shallowRef）
const refineModalTaskIndex = shallowRef<number>(-1);
const refineInstruction = shallowRef("");

// 单行快捷套用质量标准库弹窗状态
const standardPickerTaskIndex = shallowRef<number>(-1);
const standardPickerSearch = shallowRef("");

// 本月绩效计划书网格全屏预览模式（原始布尔值使用 shallowRef）
const isFullscreenGrid = shallowRef(false);

function toggleFullscreenGrid(): void {
  isFullscreenGrid.value = !isFullscreenGrid.value;
}

// 全屏预览期间锁定宿主页面滚动，卸载时确保释放避免页面永久卡死
watch(isFullscreenGrid, (active) => {
  if (typeof document === "undefined") return;
  if (active) {
    document.body.classList.add("grid-fullscreen-locked");
  } else {
    document.body.classList.remove("grid-fullscreen-locked");
  }
});

const handleFullscreenKeyDown = (e: KeyboardEvent) => {
  if (e.key !== "Escape") return;
  if (refineModalTaskIndex.value >= 0) {
    closeRefineModal();
  } else if (standardPickerTaskIndex.value >= 0) {
    closeStandardPicker();
  } else if (isFullscreenGrid.value) {
    isFullscreenGrid.value = false;
  }
};

onMounted(() => {
  if (typeof window !== "undefined") {
    window.addEventListener("keydown", handleFullscreenKeyDown);
  }
});

onUnmounted(() => {
  if (typeof document !== "undefined") {
    document.body.classList.remove("grid-fullscreen-locked");
  }
  if (typeof window !== "undefined") {
    window.removeEventListener("keydown", handleFullscreenKeyDown);
  }
});

/** 快捷润色预设指令 */
const REFINE_PRESETS = [
  "优先匹配最贴合的企业质量标准库；若确实无匹配，严格仿照上月绩效的质量目标与质量标准写法风格，紧扣当前解释说明全面量化，彻底杜绝任何主观判断",
  "进一步量化质量目标与扣分细则（补齐明确百分比/次数/时效红线与具体扣分分值），消除一切主观模糊描述，确保目标与标准条数严格一致",
  "精简条文表述，保留核心交付物、客观量化红线和扣分数值，使表格更紧凑易读",
  "调整为常规执行任务 (CPI)，按日常运维/协作交付标准细化响应时效与扣分规则",
];

/** 当前常规任务总权重 */
const totalWeight = computed(() => getNormalTasksTotalWeight(props.employee.tasks));
const isWeightExact = computed(() => Math.abs(totalWeight.value - 1.0) < 0.001);

/** 流式阶段友好标签 */
const phaseLabel = computed(() => {
  switch (props.liveProgress.phase) {
    case "thinking":
      return "模型深度思考中";
    case "streaming":
      return "实时流式生成中";
    case "retrying":
      return "自动容错重试中";
    case "parsing":
      return "规则校验与配平中";
    case "connecting":
    default:
      return "连接大模型服务";
  }
});

/** 当前弹窗中正在润色的目标任务 */
const activeRefineTask = computed<PerformanceTask | null>(() => {
  const idx = refineModalTaskIndex.value;
  if (idx < 0 || idx >= props.employee.tasks.length) return null;
  return props.employee.tasks[idx];
});

/** 过滤并按当前行“解释说明”相关性降序排列的标准库快捷选择列表 */
const filteredPickerStandards = computed(() => {
  const annotated = annotateStandards(props.standards);
  const idx = standardPickerTaskIndex.value;
  const targetTask = idx >= 0 ? props.employee.tasks[idx] : undefined;
  const queryText = targetTask ? `${targetTask.category || ""} ${targetTask.description || ""}` : "";

  // 根据当前行解释说明对全库计算相关性，优先把最佳匹配的指标与扣分细则排到最顶部
  const ranked = queryText.trim()
    ? rankStandardsForDescription(queryText, props.employee.position, annotated, -Infinity, annotated.length)
    : annotated.map((standard) => ({ standard, score: 0, confidence: "medium" as const, matchedReasons: [] as string[] }));

  const q = standardPickerSearch.value.trim().toLowerCase();
  if (!q) return ranked;
  return ranked.filter(
    (entry) =>
      entry.standard.categoryType.toLowerCase().includes(q) ||
      entry.standard.qualityTarget.toLowerCase().includes(q) ||
      entry.standard.qualityStandard.toLowerCase().includes(q),
  );
});

/** 是否展示任务编辑表格（有任务且当前非全量生成态，或出错时仍保留旧任务供查看） */
const shouldShowTaskTable = computed(() => {
  return props.employee.status !== "generating" && props.employee.tasks.length > 0;
});

function onTaskInput(index: number, field: EditableTaskField, event: Event): void {
  const target = event.target as HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement;
  emit("updateTaskField", index, field, target.value);
}

function onLevelSelectChange(index: number, event: Event): void {
  const target = event.target as HTMLSelectElement;
  emit("levelChange", index, target.value);
}

function openRefineModal(index: number): void {
  refineModalTaskIndex.value = index;
  refineInstruction.value = "";
}

function closeRefineModal(): void {
  refineModalTaskIndex.value = -1;
  refineInstruction.value = "";
}

function submitRefineModal(): void {
  const idx = refineModalTaskIndex.value;
  if (idx < 0) return;
  const instruction = refineInstruction.value.trim() || REFINE_PRESETS[0];
  emit("refineTask", idx, instruction);
  closeRefineModal();
}

function openStandardPicker(index: number): void {
  standardPickerTaskIndex.value = index;
  standardPickerSearch.value = "";
}

function closeStandardPicker(): void {
  standardPickerTaskIndex.value = -1;
  standardPickerSearch.value = "";
}

function chooseStandard(standard: QualityStandardItem): void {
  const idx = standardPickerTaskIndex.value;
  if (idx >= 0) {
    emit("applyStandard", idx, standard);
  }
  closeStandardPicker();
}
</script>

<template>
  <div class="spreadsheet-panel-card" :class="{ 'is-fullscreen': isFullscreenGrid }">
    <!-- 顶部标题与操作栏 -->
    <div class="section-title-row">
      <div class="title-group">
        <span class="section-title">
          本月绩效计划书网格预览：
          <strong class="text-accent">{{ props.employee.name || "未命名" }}</strong>
        </span>

        <!-- 实时质量自检总分徽章 -->
        <span
          v-if="props.auditReport && shouldShowTaskTable"
          class="audit-score-pill"
          :class="{
            perfect: props.auditReport.blockingErrors.length === 0 && props.auditReport.warnings.length === 0,
            warn: props.auditReport.blockingErrors.length === 0 && props.auditReport.warnings.length > 0,
            danger: props.auditReport.blockingErrors.length > 0,
          }"
        >
          <CheckCircle2
            v-if="props.auditReport.blockingErrors.length === 0 && props.auditReport.warnings.length === 0"
            :size="14"
          />
          <AlertTriangle v-else :size="14" />
          <span>
            质量自检 {{ props.auditReport.score }} 分
            <template v-if="props.auditReport.blockingErrors.length > 0">
              · {{ props.auditReport.blockingErrors.length }} 项红线待修正
            </template>
            <template v-else-if="props.auditReport.warnings.length > 0">
              · 合规通过（{{ props.auditReport.warnings.length }} 条优化建议）
            </template>
            <template v-else>· 全部规则合规</template>
          </span>
        </span>
      </div>

      <div v-if="shouldShowTaskTable" class="right-actions">
        <!-- 权重检测徽章 -->
        <span class="weight-badge" :class="{ ok: isWeightExact }">
          权重之和: {{ Math.round(totalWeight * 100) }}% ({{ isWeightExact ? "符合 100%" : "未达 100%" }})
        </span>

        <!-- 一键智能配平权重 -->
        <button
          type="button"
          class="btn btn-outline btn-sm"
          title="自动按 5% 步长配平全部常规任务权重至严格 100%，并同步合规 KPI/CPI 边界"
          :disabled="props.isBatchGenerating || props.refiningTaskIndex !== -1"
          @click="emit('autoBalance')"
        >
          <Scale :size="14" />
          <span>一键配平权重</span>
        </button>

        <!-- 一键撤销历史快照 -->
        <button
          v-if="props.canUndo"
          type="button"
          class="btn btn-outline btn-sm"
          title="恢复上一次生成或修改前的任务版本"
          :disabled="props.isBatchGenerating || props.refiningTaskIndex !== -1"
          @click="emit('undo')"
        >
          <Undo2 :size="14" />
          <span>撤销上一版</span>
        </button>

        <!-- 一键全屏预览 / 退出全屏 -->
        <button
          type="button"
          class="btn btn-outline btn-sm"
          :title="isFullscreenGrid ? '退出全屏网格预览 (Esc)' : '铺满整个屏幕以无遮挡预览和编辑绩效计划书'"
          @click="toggleFullscreenGrid"
        >
          <Minimize2 v-if="isFullscreenGrid" :size="14" />
          <Maximize2 v-else :size="14" />
          <span>{{ isFullscreenGrid ? "退出全屏" : "全屏预览" }}</span>
        </button>

        <!-- 导出 Excel -->
        <button type="button" class="btn btn-primary btn-sm-primary" @click="emit('download')">
          <Download :size="15" />
          <span>导出已填报 Excel</span>
        </button>
      </div>
    </div>

    <!-- 出错横幅（若保留了旧版任务，则在表格顶部以提示条呈现，不丢失原有数据） -->
    <div v-if="props.employee.status === 'error' && props.employee.tasks.length > 0" class="error-inline-banner">
      <AlertTriangle :size="16" class="banner-icon-err" />
      <span class="error-inline-text">最新一次推导失败（已保留原有计划表）：{{ props.employee.errorMessage }}</span>
      <button type="button" class="btn btn-outline btn-xs" @click="emit('retryGenerate')">
        <RefreshCw :size="13" />
        <span>重试</span>
      </button>
    </div>

    <!-- 详细质量自检明细区 -->
    <div
      v-if="
        shouldShowTaskTable &&
        props.auditReport &&
        (props.auditReport.blockingErrors.length > 0 || props.auditReport.warnings.length > 0)
      "
      class="audit-details-box"
    >
      <div
        v-for="(err, idx) in props.auditReport.blockingErrors"
        :key="`err-${idx}`"
        class="audit-item audit-item-error"
      >
        <AlertTriangle :size="14" class="audit-icon" />
        <span><strong>[规则红线]</strong> {{ err.message }}</span>
      </div>
      <div
        v-for="(warn, idx) in props.auditReport.warnings"
        :key="`warn-${idx}`"
        class="audit-item audit-item-warn"
      >
        <Sparkles :size="14" class="audit-icon" />
        <span><strong>[内容建议]</strong> {{ warn.message }}</span>
      </div>
    </div>

    <!-- 电子表格主体容器 -->
    <div class="spreadsheet-container">
      <!-- 态 1：SSE 实时流式生成中 -->
      <div v-if="props.employee.status === 'generating'" class="grid-placeholder">
        <div class="spinner-large"></div>
        <div class="stream-phase-badge">{{ phaseLabel }}</div>
        <h3 class="placeholder-title">
          {{ props.liveProgress.message || "正在连接大模型并对齐质量标准库..." }}
        </h3>
        <div class="stream-metrics-row">
          <span class="metric-chip">⏱️ 耗时 {{ props.elapsedSeconds }}s</span>
          <span v-if="props.liveProgress.thinkingChars > 0" class="metric-chip">
            🧠 推理思考 {{ props.liveProgress.thinkingChars }} 字
          </span>
          <span v-if="props.liveProgress.receivedChars > 0" class="metric-chip metric-highlight">
            ✍️ 已输出 {{ props.liveProgress.receivedChars }} 字
          </span>
          <span v-if="props.liveProgress.estimatedTasks > 0" class="metric-chip metric-success">
            📋 已解析约 {{ props.liveProgress.estimatedTasks }} 项任务
          </span>
        </div>
        <p v-if="props.employee.tasks.length > 0" class="preserve-hint">
          🛡️ 您的上一版绩效计划表已安全备份，取消或失败均不会丢失旧数据。
        </p>
        <div class="placeholder-actions">
          <button type="button" class="btn btn-outline" @click="emit('cancel')">
            <XCircle :size="16" />
            <span>取消等待</span>
          </button>
          <button type="button" class="btn btn-primary" @click="emit('cancelAndRetry')">
            <RefreshCw :size="16" />
            <span>立即重新推导</span>
          </button>
        </div>
      </div>

      <!-- 态 2：智能生成/编辑表格 -->
      <div v-else-if="shouldShowTaskTable" class="excel-grid-wrapper">
        <table class="excel-grid">
          <thead>
            <tr>
              <th class="col-seq">序号</th>
              <th class="col-type">类型</th>
              <th class="col-level">等级</th>
              <th class="col-weight">权重</th>
              <th class="col-cat">板块</th>
              <th class="col-desc">解释说明 (工作目标/内容)</th>
              <th class="col-time">时间目标</th>
              <th class="col-count">数量</th>
              <th class="col-quality">质量目标 (分条量化)</th>
              <th class="col-time-std">时间标准</th>
              <th class="col-count-std">数量标准</th>
              <th class="col-quality-std">质量标准 (对应扣分细则)</th>
              <th class="col-action">单行操作</th>
            </tr>
          </thead>
          <tbody>
            <tr
              v-for="(task, index) in props.employee.tasks"
              :key="index"
              :class="{
                'row-refining': props.refiningTaskIndex === index,
                'row-has-issue': Boolean(props.auditReport?.taskIssues[index]?.length),
              }"
            >
              <!-- 序号 + 质量来源标记（标:标准库 / 续:上月风格 / 量:JX1.7四维量化） + 行级质检角标 -->
              <td class="cell-seq-num">
                <div class="seq-stack">
                  <span>{{ index + 1 }}</span>
                  <span
                    v-if="task.matched_standard || task.quality_source === 'standard_library'"
                    class="matched-std-dot"
                    :title="`第一优先级·已匹配企业质量标准库：${task.matched_standard || '标准库规范'}`"
                  >
                    标
                  </span>
                  <span
                    v-else-if="task.quality_source === 'last_month_style'"
                    class="last-month-style-dot"
                    title="第二优先级·无标准库命中，已承袭上月绩效质量写法风格并结合当前解释说明量化编写"
                  >
                    续
                  </span>
                  <span
                    v-else-if="task.quality_source === 'jx17_quantized'"
                    class="jx17-quant-dot"
                    title="第三优先级·按 JX1.7 官方四维质量体系（准确性/完整性/规范性/满意度）量化生成"
                  >
                    量
                  </span>
                  <span
                    v-if="props.auditReport?.taskIssues[index]?.length"
                    class="issue-dot"
                    :title="props.auditReport.taskIssues[index].map((i) => i.message).join('\n')"
                  >
                    !
                  </span>
                </div>
              </td>

              <!-- 指标类型 (KPI / CPI) -->
              <td>
                <select
                  :value="task.type"
                  class="grid-select"
                  @change="onTaskInput(index, 'type', $event); emit('commitCellChange')"
                >
                  <option value="KPI">KPI</option>
                  <option value="CPI">CPI</option>
                </select>
              </td>

              <!-- 指标等级（变更时自动同步 KPI / CPI） -->
              <td>
                <select
                  :value="task.level"
                  class="grid-select font-s"
                  @change="onLevelSelectChange(index, $event)"
                >
                  <option value="核心战略任务">核心战略任务</option>
                  <option value="重要关键任务">重要关键任务</option>
                  <option value="常规执行任务">常规执行任务</option>
                  <option value="辅助零散任务">辅助零散任务</option>
                </select>
              </td>

              <!-- 权重 -->
              <td>
                <input
                  type="text"
                  :value="task.weight"
                  class="grid-input text-center bold-text"
                  placeholder="如 0.25 或 扣分项"
                  @input="onTaskInput(index, 'weight', $event)"
                  @change="emit('commitCellChange')"
                />
              </td>

              <!-- 所属板块 -->
              <td>
                <input
                  type="text"
                  :value="task.category"
                  class="grid-input"
                  @input="onTaskInput(index, 'category', $event)"
                  @change="emit('commitCellChange')"
                />
              </td>

              <!-- 解释说明 -->
              <td>
                <textarea
                  :value="task.description"
                  class="grid-textarea desc-textarea"
                  @input="onTaskInput(index, 'description', $event)"
                  @change="emit('commitCellChange')"
                ></textarea>
              </td>

              <!-- 时间目标 -->
              <td>
                <input
                  type="text"
                  :value="task.time_target"
                  class="grid-input"
                  @input="onTaskInput(index, 'time_target', $event)"
                  @change="emit('commitCellChange')"
                />
              </td>

              <!-- 数量目标 -->
              <td>
                <input
                  type="text"
                  :value="task.count_target"
                  class="grid-input text-center"
                  @input="onTaskInput(index, 'count_target', $event)"
                  @change="emit('commitCellChange')"
                />
              </td>

              <!-- 质量目标 -->
              <td class="highlight-objective">
                <textarea
                  :value="task.quality_target"
                  class="grid-textarea font-s"
                  @input="onTaskInput(index, 'quality_target', $event)"
                  @change="emit('commitCellChange')"
                ></textarea>
              </td>

              <!-- 时间标准 -->
              <td>
                <textarea
                  :value="task.time_standard"
                  class="grid-textarea font-s"
                  @input="onTaskInput(index, 'time_standard', $event)"
                  @change="emit('commitCellChange')"
                ></textarea>
              </td>

              <!-- 数量标准 -->
              <td>
                <input
                  type="text"
                  :value="task.count_standard"
                  class="grid-input text-center"
                  @input="onTaskInput(index, 'count_standard', $event)"
                  @change="emit('commitCellChange')"
                />
              </td>

              <!-- 质量标准 -->
              <td class="highlight-objective">
                <textarea
                  :value="task.quality_standard"
                  class="grid-textarea font-s"
                  @input="onTaskInput(index, 'quality_standard', $event)"
                  @change="emit('commitCellChange')"
                ></textarea>
              </td>

              <!-- 单行快捷操作：AI局部润色 / 套用标准库 / 删除 -->
              <td class="text-center">
                <div class="row-micro-actions">
                  <button
                    type="button"
                    class="grid-action-btn action-refine"
                    :disabled="!props.canGenerate || props.isBatchGenerating || props.refiningTaskIndex !== -1"
                    title="AI 局部润色 / 定向重生成此行（不影响其他行）"
                    @click="openRefineModal(index)"
                  >
                    <RefreshCw v-if="props.refiningTaskIndex === index" :size="13" class="animate-spin" />
                    <Wand2 v-else :size="13" />
                  </button>

                  <button
                    type="button"
                    class="grid-action-btn action-standard"
                    :disabled="props.standards.length === 0 || props.isBatchGenerating || props.refiningTaskIndex !== -1"
                    title="快捷套用企业质量标准库条款到此行"
                    @click="openStandardPicker(index)"
                  >
                    <BookOpenCheck :size="13" />
                  </button>

                  <button
                    type="button"
                    class="grid-action-btn action-delete"
                    :disabled="props.employee.tasks.length <= 4 || props.isBatchGenerating || props.refiningTaskIndex !== -1"
                    title="删除该任务行"
                    @click="emit('removeTask', index)"
                  >
                    <Trash2 :size="13" />
                  </button>
                </div>
              </td>
            </tr>
          </tbody>
        </table>

        <div class="grid-actions-row">
          <button
            type="button"
            class="btn btn-outline btn-sm"
            :disabled="props.isBatchGenerating"
            @click="emit('addTask')"
          >
            <Plus :size="14" />
            <span>新增考核项目 (任务行)</span>
          </button>
        </div>
      </div>

      <!-- 态 3：出错且无历史任务 -->
      <div v-else-if="props.employee.status === 'error'" class="grid-placeholder error-box">
        <AlertTriangle :size="48" class="text-danger" />
        <h3 class="placeholder-title">推导遇到问题</h3>
        <p class="text-danger-detail">{{ props.employee.errorMessage }}</p>
        <div class="placeholder-actions">
          <button type="button" class="btn btn-primary" @click="emit('retryGenerate')">
            <RefreshCw :size="16" />
            <span>重新推导绩效</span>
          </button>
        </div>
      </div>

      <!-- 态 4：初始空白等待状态 -->
      <div v-else class="grid-placeholder">
        <Sparkles :size="50" class="glow-icon" />
        <h3 class="placeholder-title">计划书尚未生成</h3>
        <p class="placeholder-desc">
          请在上方面板中导入上月绩效或录入本月工作安排，点击「开始智能推导本月绩效」获取可量化的正式绩效明细表。
        </p>
      </div>
    </div>

    <!-- 弹窗 A：单行 AI 局部润色 / 定向重写 -->
    <Teleport to="body">
      <div v-if="activeRefineTask" class="submodal-mask" @click.self="closeRefineModal">
        <div class="submodal-card">
          <div class="submodal-header">
            <div class="submodal-title-row">
              <Wand2 :size="18" class="submodal-icon" />
              <h4 class="submodal-title">第 {{ refineModalTaskIndex + 1 }} 行 · AI 定向局部润色</h4>
            </div>
            <button type="button" class="btn-icon-close" @click="closeRefineModal">
              <X :size="18" />
            </button>
          </div>

          <div class="submodal-body">
            <div class="target-preview-box">
              <span class="preview-chip">{{ activeRefineTask.type }} / {{ activeRefineTask.level }}</span>
              <span class="preview-desc">{{ activeRefineTask.description || activeRefineTask.category }}</span>
            </div>

            <div class="presets-section">
              <span class="sub-label">一键选用常用优化指令：</span>
              <div class="preset-chips">
                <button
                  v-for="(preset, pIdx) in REFINE_PRESETS"
                  :key="pIdx"
                  type="button"
                  class="preset-chip-btn"
                  @click="refineInstruction = preset"
                >
                  {{ preset }}
                </button>
              </div>
            </div>

            <div class="form-group">
              <label class="sub-label" for="singleRefineTextarea">自定义润色要求（仅修改当前行，保留其他行不变）：</label>
              <textarea
                id="singleRefineTextarea"
                v-model="refineInstruction"
                rows="4"
                class="submodal-textarea"
                placeholder="例如：将交付时间改为12月20日前，补充单元测试覆盖率≥85%的量化扣分细则..."
              ></textarea>
            </div>
          </div>

          <div class="submodal-footer">
            <button type="button" class="btn btn-outline" @click="closeRefineModal">取消</button>
            <button type="button" class="btn btn-primary" @click="submitRefineModal">
              <Sparkles :size="15" />
              <span>开始 AI 局部优化</span>
            </button>
          </div>
        </div>
      </div>
    </Teleport>

    <!-- 弹窗 B：单行快捷套用质量标准库 -->
    <Teleport to="body">
      <div v-if="standardPickerTaskIndex >= 0" class="submodal-mask" @click.self="closeStandardPicker">
        <div class="submodal-card submodal-card-wide">
          <div class="submodal-header">
            <div class="submodal-title-row">
              <BookOpenCheck :size="18" class="submodal-icon" />
              <h4 class="submodal-title">
                为第 {{ standardPickerTaskIndex + 1 }} 行快捷套用质量标准库（自动更新历史日期）
              </h4>
            </div>
            <button type="button" class="btn-icon-close" @click="closeStandardPicker">
              <X :size="18" />
            </button>
          </div>

          <div class="submodal-body">
            <div class="picker-search-wrap">
              <Search :size="14" class="picker-search-icon" />
              <input
                v-model="standardPickerSearch"
                type="text"
                class="picker-search-input"
                placeholder="搜索标准分类或扣分关键词（如：功能开发、测试、无人机、线上问题）..."
              />
            </div>

            <div class="picker-list">
              <div
                v-for="(entry, sIdx) in filteredPickerStandards"
                :key="`${entry.standard.id}-${sIdx}`"
                class="picker-item"
                :class="{ 'picker-item-best': entry.score >= 6.5 }"
                @click="chooseStandard(entry.standard)"
              >
                <div class="picker-item-header">
                  <div class="picker-title-left">
                    <strong class="picker-item-title">{{ entry.standard.displayName }}</strong>
                    <span v-if="entry.score >= 6.5" class="picker-rec-badge best">最佳匹配</span>
                    <span v-else-if="entry.score >= 2.5" class="picker-rec-badge">推荐匹配</span>
                    <span v-if="entry.matchedReasons.length > 0" class="picker-reason-text">
                      {{ entry.matchedReasons.slice(0, 2).join(" · ") }}
                    </span>
                  </div>
                  <span class="picker-apply-tag">点击套用</span>
                </div>
                <div class="picker-item-cols">
                  <div class="picker-col">
                    <span class="picker-col-label">质量目标（{{ entry.standard.targetClauseCount }} 条）</span>
                    <div class="picker-col-text">{{ entry.standard.qualityTarget }}</div>
                  </div>
                  <div class="picker-col">
                    <span class="picker-col-label">质量标准 / 扣分细则（{{ entry.standard.standardClauseCount }} 条）</span>
                    <div class="picker-col-text picker-col-deduct">{{ entry.standard.qualityStandard }}</div>
                  </div>
                </div>
              </div>

              <div v-if="filteredPickerStandards.length === 0" class="picker-empty">
                未找到匹配的标准条目
              </div>
            </div>
          </div>
        </div>
      </div>
    </Teleport>
  </div>
</template>

<style scoped>
:global(body.grid-fullscreen-locked) {
  overflow: hidden !important;
}

.spreadsheet-panel-card {
  background: rgba(255, 255, 255, 0.015);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 16px 14px;
  display: flex;
  flex-direction: column;
  gap: 12px;
  text-align: left;
  width: 100%;
  box-sizing: border-box;
}

/* 一键全屏网格预览模式：铺满 100vw x 100vh 视口，内部表格独立滚动且表头吸顶 */
.spreadsheet-panel-card.is-fullscreen {
  position: fixed;
  inset: 0;
  z-index: 9998;
  width: 100vw;
  height: 100vh;
  max-width: none;
  border-radius: 0;
  border: none;
  background: #0f172a;
  padding: 16px 18px;
  overflow: hidden;
}

.spreadsheet-panel-card.is-fullscreen .spreadsheet-container {
  flex: 1;
  min-height: 0;
}

.spreadsheet-panel-card.is-fullscreen .excel-grid-wrapper {
  flex: 1;
  min-height: 0;
  overflow: auto;
}

.section-title-row {
  display: flex;
  justify-content: space-between;
  align-items: center;
  flex-wrap: wrap;
  gap: 12px;
  border-bottom: 1px solid var(--border);
  padding-bottom: 12px;
}

.title-group {
  display: flex;
  align-items: center;
  gap: 12px;
  flex-wrap: wrap;
}

.section-title {
  font-size: 1.05rem;
  color: var(--text-h);
  font-weight: 600;
}

.text-accent {
  color: #c084fc;
}

.audit-score-pill {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 0.78rem;
  font-weight: 600;
  padding: 4px 10px;
  border-radius: 20px;
}

.audit-score-pill.perfect {
  background: rgba(16, 185, 129, 0.12);
  border: 1px solid rgba(16, 185, 129, 0.35);
  color: #34d399;
}

.audit-score-pill.warn {
  background: rgba(245, 158, 11, 0.12);
  border: 1px solid rgba(245, 158, 11, 0.35);
  color: #fbbf24;
}

.audit-score-pill.danger {
  background: rgba(239, 68, 68, 0.12);
  border: 1px solid rgba(239, 68, 68, 0.35);
  color: #f87171;
}

.right-actions {
  display: flex;
  align-items: center;
  gap: 10px;
  flex-wrap: wrap;
}

.weight-badge {
  font-size: 0.775rem;
  padding: 5px 10px;
  border-radius: 6px;
  background: rgba(239, 68, 68, 0.1);
  border: 1px solid rgba(239, 68, 68, 0.25);
  color: #ef4444;
  font-weight: 700;
}

.weight-badge.ok {
  background: rgba(16, 185, 129, 0.1);
  border-color: rgba(16, 185, 129, 0.25);
  color: #10b981;
}

.error-inline-banner {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 14px;
  border-radius: 6px;
  background: rgba(239, 68, 68, 0.08);
  border: 1px solid rgba(239, 68, 68, 0.28);
  color: #fca5a5;
  font-size: 0.82rem;
}

.banner-icon-err {
  color: #ef4444;
  flex-shrink: 0;
}

.error-inline-text {
  flex: 1;
}

.audit-details-box {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 10px 14px;
  border-radius: 8px;
  background: rgba(15, 23, 42, 0.45);
  border: 1px solid rgba(255, 255, 255, 0.08);
}

.audit-item {
  display: flex;
  align-items: flex-start;
  gap: 8px;
  font-size: 0.79rem;
  line-height: 1.45;
}

.audit-icon {
  flex-shrink: 0;
  margin-top: 2px;
}

.audit-item-error {
  color: #f87171;
}

.audit-item-warn {
  color: #fbbf24;
}

.spreadsheet-container {
  border: 1px solid var(--border);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.004);
  overflow: hidden;
  min-height: 250px;
  display: flex;
  flex-direction: column;
}

.excel-grid-wrapper {
  overflow-x: auto;
  width: 100%;
}

.excel-grid {
  width: 100%;
  border-collapse: collapse;
  text-align: left;
  font-size: 0.825rem;
}

.excel-grid th,
.excel-grid td {
  padding: 7px 7px;
  border-bottom: 1px solid var(--border);
  border-right: 1px solid var(--border);
  vertical-align: top;
}

.excel-grid th {
  position: sticky;
  top: 0;
  z-index: 5;
  background: #172033;
  color: var(--text-h);
  font-weight: 600;
  font-size: 0.78rem;
  padding: 9px 6px;
  white-space: nowrap;
}

.excel-grid tr:hover td {
  background: rgba(255, 255, 255, 0.015);
}

.row-refining td {
  background: rgba(168, 85, 247, 0.07) !important;
}

.row-has-issue td:first-child {
  box-shadow: inset 3px 0 0 #f59e0b;
}

/* 宽屏紧凑比例分配：标准 1920px 显示器下 13 列一屏尽收眼底，窄屏平滑横向滚动 */
.col-seq {
  width: 42px;
  text-align: center;
}
.col-type {
  width: 72px;
}
.col-level {
  width: 126px;
}
.col-weight {
  width: 82px;
}
.col-cat {
  width: 104px;
}
.col-desc {
  min-width: 185px;
  width: 15%;
  text-align: center;
}
.col-time {
  width: 124px;
}
.col-count {
  width: 58px;
}
.col-quality {
  min-width: 245px;
  width: 22%;
}
.col-time-std {
  min-width: 118px;
  width: 9%;
}
.col-count-std {
  width: 68px;
}
.col-quality-std {
  min-width: 245px;
  width: 22%;
}
.col-action {
  width: 64px;
  text-align: center;
}

.cell-seq-num {
  text-align: center;
  background: rgba(255, 255, 255, 0.015);
  font-weight: 600;
  color: var(--text);
  user-select: none;
}

.seq-stack {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 5px;
}

.matched-std-dot {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 18px;
  border-radius: 4px;
  font-size: 0.65rem;
  background: rgba(16, 185, 129, 0.16);
  border: 1px solid rgba(16, 185, 129, 0.35);
  color: #34d399;
  cursor: help;
}

.last-month-style-dot {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 18px;
  border-radius: 4px;
  font-size: 0.65rem;
  background: rgba(168, 85, 247, 0.16);
  border: 1px solid rgba(168, 85, 247, 0.38);
  color: #d8b4fe;
  cursor: help;
}

.jx17-quant-dot {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 18px;
  border-radius: 4px;
  font-size: 0.65rem;
  background: rgba(59, 130, 246, 0.16);
  border: 1px solid rgba(59, 130, 246, 0.38);
  color: #93c5fd;
  cursor: help;
}

.issue-dot {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 18px;
  border-radius: 50%;
  font-size: 0.7rem;
  font-weight: 700;
  background: rgba(245, 158, 11, 0.18);
  border: 1px solid rgba(245, 158, 11, 0.45);
  color: #fbbf24;
  cursor: help;
}

.grid-input {
  background: transparent;
  border: 1px solid transparent;
  color: var(--text-h);
  padding: 4px 6px;
  width: 100%;
  box-sizing: border-box;
  font-size: 0.825rem;
  border-radius: 4px;
  outline: none;
  transition: all 0.2s;
}

.grid-input:hover {
  border-color: rgba(255, 255, 255, 0.15);
  background: rgba(255, 255, 255, 0.02);
}

.grid-input:focus {
  border-color: var(--accent);
  background: rgba(255, 255, 255, 0.06);
  box-shadow: 0 0 0 2px var(--accent-bg);
}

.grid-select {
  appearance: none;
  background-image: url("data:image/svg+xml;charset=utf-8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23a855f7' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpolyline points='6 9 12 15 18 9'/%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 8px center;
  background-size: 12px;
  background-color: rgba(255, 255, 255, 0.03);
  border: 1px solid var(--border);
  color: var(--text-h);
  padding: 4px 24px 4px 8px;
  border-radius: 4px;
  outline: none;
  font-size: 0.8rem;
  width: 100%;
  cursor: pointer;
}

.grid-select option {
  background-color: #1e293b;
  color: #f8fafc;
}

.grid-textarea {
  text-align: left;
  background: transparent;
  border: 1px solid transparent;
  color: var(--text-h);
  padding: 8px;
  width: 100%;
  height: 105px;
  resize: vertical;
  box-sizing: border-box;
  font-size: 0.825rem;
  line-height: 1.48;
  font-family: inherit;
  outline: none;
  border-radius: 4px;
  transition: all 0.2s;
}

.desc-textarea {
  text-align: center;
}

.grid-textarea:hover {
  border-color: rgba(255, 255, 255, 0.15);
  background: rgba(255, 255, 255, 0.02);
}

.grid-textarea:focus {
  border-color: var(--accent);
  background: rgba(255, 255, 255, 0.06);
  box-shadow: 0 0 0 2px var(--accent-bg);
}

.highlight-objective {
  background: rgba(168, 85, 247, 0.008);
}

.font-s {
  font-size: 0.76rem;
}

.bold-text {
  font-weight: 700;
}

.text-center {
  text-align: center;
}

/* 行内微操按钮组 */
.row-micro-actions {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
}

.grid-action-btn {
  width: 28px;
  height: 28px;
  border-radius: 6px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
  transition: all 0.2s ease;
  border: 1px solid rgba(255, 255, 255, 0.1);
  background: rgba(255, 255, 255, 0.03);
  color: #cbd5e1;
}

.grid-action-btn:disabled {
  opacity: 0.28;
  cursor: not-allowed;
}

.action-refine {
  color: #c084fc;
  border-color: rgba(168, 85, 247, 0.28);
  background: rgba(168, 85, 247, 0.08);
}

.action-refine:hover:not(:disabled) {
  background: rgba(168, 85, 247, 0.24);
  border-color: #a855f7;
  color: #ffffff;
}

.action-standard {
  color: #34d399;
  border-color: rgba(16, 185, 129, 0.28);
  background: rgba(16, 185, 129, 0.08);
}

.action-standard:hover:not(:disabled) {
  background: rgba(16, 185, 129, 0.22);
  border-color: #10b981;
  color: #ffffff;
}

.action-delete {
  color: #94a3b8;
  border-color: rgba(239, 68, 68, 0.18);
  background: rgba(239, 68, 68, 0.05);
}

.action-delete:hover:not(:disabled) {
  background: rgba(239, 68, 68, 0.2);
  border-color: #ef4444;
  color: #ef4444;
}

.grid-actions-row {
  padding: 12px 16px;
  background: rgba(255, 255, 255, 0.01);
  border-top: 1px solid var(--border);
}

/* 占位与流式生成反馈区 */
.grid-placeholder {
  padding: 64px 32px;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 12px;
  text-align: center;
  flex-grow: 1;
}

.error-box {
  background: rgba(239, 68, 68, 0.02);
}

.glow-icon {
  color: var(--accent);
  opacity: 0.55;
}

.stream-phase-badge {
  font-size: 0.76rem;
  font-weight: 700;
  padding: 4px 12px;
  border-radius: 20px;
  background: rgba(168, 85, 247, 0.16);
  border: 1px solid rgba(168, 85, 247, 0.38);
  color: #d8b4fe;
}

.placeholder-title {
  margin: 0;
  font-size: 1.05rem;
  color: var(--text-h);
}

.placeholder-desc {
  margin: 0;
  font-size: 0.85rem;
  color: var(--text);
  max-width: 500px;
  line-height: 1.6;
}

.stream-metrics-row {
  display: flex;
  flex-wrap: wrap;
  justify-content: center;
  gap: 8px;
  margin-top: 4px;
}

.metric-chip {
  font-size: 0.78rem;
  padding: 4px 10px;
  border-radius: 6px;
  background: rgba(255, 255, 255, 0.05);
  border: 1px solid rgba(255, 255, 255, 0.1);
  color: #cbd5e1;
}

.metric-highlight {
  color: #c084fc;
  border-color: rgba(168, 85, 247, 0.35);
}

.metric-success {
  color: #34d399;
  border-color: rgba(16, 185, 129, 0.35);
}

.preserve-hint {
  margin: 4px 0 0;
  font-size: 0.78rem;
  color: #34d399;
}

.placeholder-actions {
  margin-top: 14px;
  display: flex;
  gap: 12px;
  justify-content: center;
}

.text-danger {
  color: #ef4444;
}

.text-danger-detail {
  font-size: 0.82rem;
  color: #f87171;
  max-width: 560px;
  word-break: break-word;
  margin: 0;
}

.spinner-large {
  width: 40px;
  height: 40px;
  border: 3px solid rgba(255, 255, 255, 0.1);
  border-radius: 50%;
  border-top-color: var(--accent);
  animation: spin 1s linear infinite;
}

.animate-spin {
  animation: spin 1s linear infinite;
}

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}

/* 通用按钮 */
.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  font-size: 0.85rem;
  font-weight: 600;
  padding: 8px 16px;
  border-radius: 8px;
  cursor: pointer;
  border: 1px solid rgba(255, 255, 255, 0.08);
  transition: all 0.2s ease;
  background: rgba(255, 255, 255, 0.03);
  color: var(--text-h);
}

.btn-sm {
  padding: 6px 12px;
  font-size: 0.8rem;
}

.btn-xs {
  padding: 4px 10px;
  font-size: 0.76rem;
}

.btn-sm-primary {
  padding: 7px 14px;
  font-size: 0.82rem;
}

.btn-primary {
  background: linear-gradient(135deg, #a855f7 0%, #6366f1 100%);
  color: #ffffff;
  border-color: rgba(255, 255, 255, 0.15);
}

.btn-primary:hover:not(:disabled) {
  transform: translateY(-1px);
  box-shadow: 0 6px 18px rgba(168, 85, 247, 0.35);
}

.btn-outline {
  background: rgba(255, 255, 255, 0.02);
  border-color: var(--border);
  color: var(--text);
}

.btn-outline:hover:not(:disabled) {
  background: rgba(255, 255, 255, 0.08);
  border-color: rgba(168, 85, 247, 0.5);
  color: var(--text-h);
}

.btn:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

/* 轻量局部润色/标准库子弹窗 */
.submodal-mask {
  position: fixed;
  inset: 0;
  background: rgba(0, 0, 0, 0.72);
  backdrop-filter: blur(8px);
  z-index: 99999;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 20px;
}

.submodal-card {
  width: 620px;
  max-width: 95vw;
  max-height: 86vh;
  background: #111827;
  border: 1px solid rgba(255, 255, 255, 0.14);
  border-radius: 14px;
  box-shadow: 0 24px 48px rgba(0, 0, 0, 0.75);
  display: flex;
  flex-direction: column;
  overflow: hidden;
}

.submodal-card-wide {
  width: 860px;
}

.submodal-header {
  padding: 16px 20px;
  border-bottom: 1px solid rgba(255, 255, 255, 0.08);
  display: flex;
  align-items: center;
  justify-content: space-between;
}

.submodal-title-row {
  display: flex;
  align-items: center;
  gap: 8px;
}

.submodal-icon {
  color: #c084fc;
}

.submodal-title {
  margin: 0;
  font-size: 1rem;
  color: #f8fafc;
}

.btn-icon-close {
  background: transparent;
  border: none;
  color: #94a3b8;
  cursor: pointer;
  padding: 4px;
  border-radius: 6px;
}

.btn-icon-close:hover {
  background: rgba(255, 255, 255, 0.1);
  color: #ffffff;
}

.submodal-body {
  padding: 18px 20px;
  overflow-y: auto;
  display: flex;
  flex-direction: column;
  gap: 14px;
}

.target-preview-box {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 12px;
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.03);
  border: 1px solid rgba(255, 255, 255, 0.08);
  font-size: 0.82rem;
}

.preview-chip {
  padding: 2px 8px;
  border-radius: 4px;
  background: rgba(168, 85, 247, 0.16);
  color: #d8b4fe;
  font-weight: 600;
  white-space: nowrap;
}

.preview-desc {
  color: #e2e8f0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.sub-label {
  display: block;
  font-size: 0.8rem;
  font-weight: 600;
  color: #cbd5e1;
  margin-bottom: 6px;
}

.preset-chips {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.preset-chip-btn {
  text-align: left;
  padding: 8px 12px;
  border-radius: 6px;
  background: rgba(255, 255, 255, 0.03);
  border: 1px solid rgba(255, 255, 255, 0.09);
  color: #cbd5e1;
  font-size: 0.8rem;
  cursor: pointer;
  transition: all 0.2s;
}

.preset-chip-btn:hover {
  border-color: rgba(168, 85, 247, 0.5);
  background: rgba(168, 85, 247, 0.12);
  color: #ffffff;
}

.submodal-textarea {
  width: 100%;
  box-sizing: border-box;
  background: rgba(0, 0, 0, 0.3);
  border: 1px solid rgba(255, 255, 255, 0.12);
  border-radius: 8px;
  color: #f8fafc;
  padding: 10px 12px;
  font-family: inherit;
  font-size: 0.85rem;
  line-height: 1.5;
  outline: none;
  resize: vertical;
}

.submodal-textarea:focus {
  border-color: var(--accent);
}

.submodal-footer {
  padding: 14px 20px;
  border-top: 1px solid rgba(255, 255, 255, 0.08);
  display: flex;
  justify-content: flex-end;
  gap: 10px;
}

/* 标准库快捷选择器 */
.picker-search-wrap {
  position: relative;
}

.picker-search-icon {
  position: absolute;
  left: 12px;
  top: 50%;
  transform: translateY(-50%);
  color: #64748b;
}

.picker-search-input {
  width: 100%;
  box-sizing: border-box;
  padding: 9px 12px 9px 34px;
  border-radius: 8px;
  background: rgba(0, 0, 0, 0.32);
  border: 1px solid rgba(255, 255, 255, 0.12);
  color: #f8fafc;
  font-size: 0.84rem;
  outline: none;
}

.picker-search-input:focus {
  border-color: var(--accent);
}

.picker-list {
  display: flex;
  flex-direction: column;
  gap: 10px;
  max-height: 55vh;
  overflow-y: auto;
}

.picker-item {
  padding: 12px 14px;
  border-radius: 10px;
  background: rgba(255, 255, 255, 0.03);
  border: 1px solid rgba(255, 255, 255, 0.08);
  cursor: pointer;
  transition: all 0.2s;
}

.picker-item:hover {
  border-color: rgba(16, 185, 129, 0.5);
  background: rgba(16, 185, 129, 0.06);
}

.picker-item-best {
  border-color: rgba(16, 185, 129, 0.35);
  background: rgba(16, 185, 129, 0.04);
}

.picker-item-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  gap: 10px;
  margin-bottom: 8px;
  flex-wrap: wrap;
}

.picker-title-left {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-wrap: wrap;
}

.picker-rec-badge {
  font-size: 0.7rem;
  font-weight: 700;
  padding: 2px 7px;
  border-radius: 10px;
  background: rgba(245, 158, 11, 0.16);
  border: 1px solid rgba(245, 158, 11, 0.4);
  color: #fbbf24;
}

.picker-rec-badge.best {
  background: rgba(16, 185, 129, 0.18);
  border-color: rgba(16, 185, 129, 0.45);
  color: #34d399;
}

.picker-reason-text {
  font-size: 0.73rem;
  color: #94a3b8;
}

.picker-item-title {
  color: #f8fafc;
  font-size: 0.9rem;
}

.picker-apply-tag {
  font-size: 0.74rem;
  padding: 2px 8px;
  border-radius: 4px;
  background: rgba(16, 185, 129, 0.16);
  color: #34d399;
  font-weight: 600;
}

.picker-item-cols {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 12px;
}

.picker-col-label {
  display: block;
  font-size: 0.72rem;
  color: #94a3b8;
  margin-bottom: 4px;
}

.picker-col-text {
  font-size: 0.77rem;
  color: #cbd5e1;
  white-space: pre-wrap;
  line-height: 1.45;
}

.picker-col-deduct {
  color: #fcd34d;
}

.picker-empty {
  text-align: center;
  padding: 28px;
  color: #94a3b8;
  font-size: 0.85rem;
}
</style>
