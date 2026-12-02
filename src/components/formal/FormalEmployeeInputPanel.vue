<script setup lang="ts">
/**
 * @fileoverview 正式员工基础信息、上月绩效导入回填与本月工作安排输入面板组件。
 * 职责：
 * 1. 完整呈现并编辑全部 7 项 Excel 头部元数据（所属公司、被考核人、所属部门、岗位/职位、考核人、考核人部门、考核人职位）；
 * 2. 提供一键导入上月绩效 Excel 入口，导入后清晰反馈自动回填的头部字段摘要并支持展开查阅解析的上月内容；
 * 3. 提供全宽本月工作安排输入区，并实时展示预解析行数与预计任务构成（常规任务数 + 市场侧扣分项状态）；
 * 4. 提供内容生成偏好控制栏（量化严格度、市场侧扣分项策略、本次附加指令）及单人生成/取消/重推操作。
 * 遵循 Vue 3 最佳实践（Props Down / Events Up、shallowRef、computed 派生）与 Google TS 编码标准。
 */

import { computed, shallowRef } from "vue";
import type { FormalEmployeeRow } from "../../store";
import {
  isDevPositionByTitle,
  parseWorkInputLines,
  type FormalGenerationPreferences,
  type GenerationStrictness,
} from "../../utils/geminiHelper";
import {
  ChevronDown,
  ChevronUp,
  RefreshCw,
  RotateCcw,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  Upload,
  XCircle,
} from "lucide-vue-next";

/** 可编辑的员工文本字段键名联合类型 */
export type EditableEmployeeField =
  | "company"
  | "name"
  | "department"
  | "position"
  | "evaluator"
  | "evaluatorDepartment"
  | "evaluatorPosition"
  | "lastMonthPerformance"
  | "thisMonthWorkContent";

interface Props {
  /** 当前编辑的员工数据（只读 Props，变更一律通过 emit 通知父组件） */
  employee: FormalEmployeeRow;
  /** 生成偏好配置 */
  preferences: FormalGenerationPreferences;
  /** 是否满足发起 AI 生成的凭据条件 */
  canGenerate: boolean;
  /** 是否处于全员批量生成中 */
  isBatchGenerating: boolean;
  /** 当前员工是否允许删除 */
  canDelete: boolean;
  /** 当前生成已耗时（秒） */
  elapsedSeconds: number;
}

interface Emits {
  updateField: [field: EditableEmployeeField, value: string];
  commitHeaderChange: [];
  updatePreference: [patch: Partial<FormalGenerationPreferences>];
  uploadLastMonth: [file: File];
  generate: [];
  cancel: [];
  cancelAndRetry: [];
  remove: [];
}

const props = defineProps<Props>();
const emit = defineEmits<Emits>();

// 控制“上月绩效详情预览”与“生成偏好高级选项”折叠态（原始布尔值使用 shallowRef）
const showLastMonthDetail = shallowRef(false);
const showAdvancedOptions = shallowRef(true);

/** 实时解析本月工作安排有效行数 */
const recognizedWorkLines = computed(() => parseWorkInputLines(props.employee.thisMonthWorkContent));

/** 根据岗位与用户偏好实时判断是否会附带“市场侧临时新增开发任务” */
const autoDetectedDevRole = computed(() => isDevPositionByTitle(props.employee.position));

const willIncludeMarketTask = computed(() => {
  if (props.preferences.marketTaskMode === "include") return true;
  if (props.preferences.marketTaskMode === "exclude") return false;
  return autoDetectedDevRole.value;
});

/** 预计生成的常规任务条数 */
const estimatedNormalTaskCount = computed(() => Math.max(4, recognizedWorkLines.value.length));

/** 输入预解析实时提示文案 */
const workPlanPreviewHint = computed(() => {
  const lineCount = recognizedWorkLines.value.length;
  const marketSuffix = willIncludeMarketTask.value ? " + 1 项市场侧扣分项" : "";
  if (lineCount === 0) {
    return `尚未填写本月工作内容（将按岗位与上月绩效自动规划至少 4 项常规任务${marketSuffix}）`;
  }
  if (lineCount < 4) {
    return `已识别 ${lineCount} 条独立工作项 · 将严格 1:1 保留并智能补齐至 ${estimatedNormalTaskCount.value} 项常规任务${marketSuffix}`;
  }
  return `已识别 ${lineCount} 条独立工作项 · 将严格 1:1 映射生成 ${lineCount} 项常规任务${marketSuffix}`;
});

/** 生成主按钮文字 */
const primaryButtonLabel = computed(() => {
  if (props.employee.status === "generating") {
    return `推导进行中 (${props.elapsedSeconds}s)... 点击可重新推导`;
  }
  if (props.employee.status === "error") {
    return "推导失败，点击重新推导";
  }
  if (props.employee.status === "success" && props.employee.tasks.length > 0) {
    return "重新智能推导本月绩效";
  }
  return "开始智能推导本月绩效";
});

function onFieldInput(field: EditableEmployeeField, event: Event): void {
  const target = event.target as HTMLInputElement | HTMLTextAreaElement;
  emit("updateField", field, target.value);
}

function onLastMonthFileChange(event: Event): void {
  const target = event.target as HTMLInputElement;
  const file = target.files?.[0];
  if (file) {
    emit("uploadLastMonth", file);
  }
  target.value = "";
}

function onStrictnessChange(value: GenerationStrictness): void {
  emit("updatePreference", { strictness: value });
}

function onMarketModeChange(event: Event): void {
  const value = (event.target as HTMLSelectElement).value as FormalGenerationPreferences["marketTaskMode"];
  emit("updatePreference", { marketTaskMode: value });
}

function onExtraInstructionInput(event: Event): void {
  const value = (event.target as HTMLInputElement).value;
  emit("updatePreference", { extraInstruction: value });
}
</script>

<template>
  <div class="input-panel-card">
    <!-- 顶部快捷导入上月绩效 Excel（导入后自动回填下方全部 7 项头部信息） -->
    <div class="import-banner-box">
      <div class="import-banner-top">
        <label class="field-label import-label">
          上月绩效数据源（一键导入上月 Excel，自动识别并回填公司、部门、考核人、职位等全部头部信息与历史任务）
        </label>
        <button
          v-if="props.employee.lastMonthPerformance"
          type="button"
          class="toggle-link-btn"
          @click="showLastMonthDetail = !showLastMonthDetail"
        >
          <span>{{ showLastMonthDetail ? "收起上月解析内容" : "查看/编辑上月解析内容" }}</span>
          <ChevronUp v-if="showLastMonthDetail" :size="14" />
          <ChevronDown v-else :size="14" />
        </button>
      </div>

      <div class="file-upload-row">
        <label
          class="btn btn-outline upload-btn-full"
          :class="{ 'has-file': Boolean(props.employee.lastMonthPerformance) }"
        >
          <Upload :size="15" />
          <span>
            {{
              props.employee.lastMonthPerformance
                ? "重新导入上月 Excel 表单（再次自动回填全部头部信息）"
                : "一键导入上月 Excel 表单（自动回填公司 / 部门 / 姓名 / 职位 / 考核人及历史任务）"
            }}
          </span>
          <input
            type="file"
            accept=".xlsx"
            class="hidden-input"
            :disabled="props.isBatchGenerating"
            @change="onLastMonthFileChange"
          />
        </label>
      </div>

      <!-- 回填字段清晰回显摘要 -->
      <div v-if="props.employee.lastImportSummary" class="imported-summary-bar">
        ✅ {{ props.employee.lastImportSummary }}
      </div>
      <div v-else-if="props.employee.lastMonthPerformance" class="imported-summary-bar">
        ✅ 已载入上月绩效上下文，AI 推导时将自动继承专业口径与扣分尺度。
      </div>

      <!-- 可折叠的上月绩效文本预览/手动补充 -->
      <div v-if="showLastMonthDetail" class="last-month-collapse">
        <textarea
          :value="props.employee.lastMonthPerformance"
          rows="6"
          class="form-control textarea"
          placeholder="可在此查看导入的上月绩效内容或手动粘贴补充..."
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('lastMonthPerformance', $event)"
        ></textarea>
      </div>
    </div>

    <!-- 员工与考核人完整 7 项头部信息表单（与 JX1.7 模板单元格 1:1 映射） -->
    <div class="header-fields-grid">
      <div class="form-group">
        <label class="field-label">所属公司 (D2)</label>
        <input
          type="text"
          :value="props.employee.company || ''"
          class="form-control"
          placeholder="例如：四川久宏川科技有限公司"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('company', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
      <div class="form-group">
        <label class="field-label">被考核人姓名 (D3)</label>
        <input
          type="text"
          :value="props.employee.name"
          class="form-control"
          placeholder="例如：杨砚翔"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('name', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
      <div class="form-group">
        <label class="field-label">被考核人所属部门 (H3)</label>
        <input
          type="text"
          :value="props.employee.department || ''"
          class="form-control"
          placeholder="例如：软件研发部"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('department', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
      <div class="form-group">
        <label class="field-label">被考核人岗位/职位 (L3)</label>
        <input
          type="text"
          :value="props.employee.position"
          class="form-control"
          placeholder="例如：APP开发工程师"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('position', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
      <div class="form-group">
        <label class="field-label">考核人姓名 (D4)</label>
        <input
          type="text"
          :value="props.employee.evaluator || ''"
          class="form-control"
          placeholder="例如：李杰、张剑锋"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('evaluator', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
      <div class="form-group">
        <label class="field-label">考核人所属部门 (H4)</label>
        <input
          type="text"
          :value="props.employee.evaluatorDepartment || ''"
          class="form-control"
          placeholder="例如：软件研发部"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('evaluatorDepartment', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
      <div class="form-group">
        <label class="field-label">考核人岗位/职位 (L4)</label>
        <input
          type="text"
          :value="props.employee.evaluatorPosition || ''"
          class="form-control"
          placeholder="例如：软件研发部经理、主管"
          :disabled="props.isBatchGenerating"
          @input="onFieldInput('evaluatorPosition', $event)"
          @change="emit('commitHeaderChange')"
        />
      </div>
    </div>

    <!-- 本月工作安排核心输入区 + 实时行数预解析条 -->
    <div class="form-group work-content-group">
      <div class="work-label-row">
        <label class="field-label large-label">
          本月主要工作内容安排与计划要求（一行严格对应一项指标，建议写清具体系统模块与截止日期）
        </label>
        <span class="line-preview-pill" :class="{ active: recognizedWorkLines.length > 0 }">
          {{ workPlanPreviewHint }}
        </span>
      </div>
      <textarea
        :value="props.employee.thisMonthWorkContent"
        rows="10"
        placeholder="请在此输入本月任务计划，一行一条，例如：&#10;1. 甲烷探测器APP开发：12月22日前完成手持端视频播放、图片截图和历史报警查询功能开发与提测。&#10;2. 无人机模块升级：配合后端实现V2.1.8版本安卓端和鸿蒙端对接联调。&#10;3. 线上问题处理：负责解决测试及业务反馈的APP侧缺陷，BUG解决率≥90%。"
        class="form-control textarea large-textarea"
        :disabled="props.isBatchGenerating"
        @input="onFieldInput('thisMonthWorkContent', $event)"
      ></textarea>
    </div>

    <!-- 内容生成偏好调控栏 -->
    <div class="preferences-box">
      <button
        type="button"
        class="preferences-toggle"
        @click="showAdvancedOptions = !showAdvancedOptions"
      >
        <SlidersHorizontal :size="14" />
        <span>内容生成偏好与定向控制</span>
        <ChevronUp v-if="showAdvancedOptions" :size="14" class="toggle-arrow" />
        <ChevronDown v-else :size="14" class="toggle-arrow" />
      </button>

      <div v-show="showAdvancedOptions" class="preferences-body">
        <div class="pref-item">
          <span class="pref-label">量化严格度</span>
          <div class="segmented-group">
            <button
              type="button"
              class="seg-btn"
              :class="{ active: props.preferences.strictness === 'balanced' }"
              :disabled="props.isBatchGenerating"
              @click="onStrictnessChange('balanced')"
            >
              标准均衡
            </button>
            <button
              type="button"
              class="seg-btn"
              :class="{ active: props.preferences.strictness === 'strict' }"
              :disabled="props.isBatchGenerating"
              @click="onStrictnessChange('strict')"
            >
              严格量化
            </button>
            <button
              type="button"
              class="seg-btn"
              :class="{ active: props.preferences.strictness === 'concise' }"
              :disabled="props.isBatchGenerating"
              @click="onStrictnessChange('concise')"
            >
              精简高效
            </button>
          </div>
        </div>

        <div class="pref-item">
          <label class="pref-label" for="marketTaskModeSelect">市场侧开发扣分项</label>
          <select
            id="marketTaskModeSelect"
            :value="props.preferences.marketTaskMode"
            class="pref-select"
            :disabled="props.isBatchGenerating"
            @change="onMarketModeChange"
          >
            <option value="auto">
              按岗位自动判定（当前判定：{{ autoDetectedDevRole ? "开发岗 · 自动附带" : "非开发岗 · 不附带" }}）
            </option>
            <option value="include">始终附带“市场侧临时新增开发任务”</option>
            <option value="exclude">本次不附带该扣分项</option>
          </select>
        </div>

        <div class="pref-item pref-item-grow">
          <label class="pref-label" for="extraInstructionInput">本次补充微调指令（可选）</label>
          <input
            id="extraInstructionInput"
            type="text"
            :value="props.preferences.extraInstruction"
            class="pref-input"
            placeholder="例如：所有交付日期统一截止至26日前；重点突出性能指标..."
            :disabled="props.isBatchGenerating"
            @input="onExtraInstructionInput"
          />
        </div>
      </div>
    </div>

    <!-- 底部主操作按钮栏 -->
    <div class="panel-actions">
      <button
        type="button"
        class="btn btn-primary btn-lg"
        :disabled="!props.canGenerate || props.isBatchGenerating"
        @click="props.employee.status === 'generating' ? emit('cancelAndRetry') : emit('generate')"
      >
        <RefreshCw v-if="props.employee.status === 'generating'" :size="16" class="animate-spin" />
        <RotateCcw v-else-if="props.employee.status === 'error'" :size="16" />
        <Sparkles v-else :size="16" />
        <span>{{ primaryButtonLabel }}</span>
      </button>

      <button
        v-if="props.employee.status === 'generating'"
        type="button"
        class="btn btn-outline btn-lg text-danger"
        title="中止当前推导并无损保留上一版计划表"
        @click="emit('cancel')"
      >
        <XCircle :size="16" />
        <span>取消推导</span>
      </button>

      <button
        type="button"
        class="btn btn-outline text-danger btn-lg"
        :disabled="props.isBatchGenerating || !props.canDelete"
        @click="emit('remove')"
      >
        <Trash2 :size="16" />
        <span>删除此员工</span>
      </button>
    </div>
  </div>
</template>

<style scoped>
.hidden-input {
  display: none;
}

.input-panel-card {
  background: rgba(255, 255, 255, 0.015);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 22px 24px;
  display: flex;
  flex-direction: column;
  gap: 18px;
  text-align: left;
}

.import-banner-box {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 14px 16px;
  background: rgba(168, 85, 247, 0.04);
  border: 1px dashed rgba(168, 85, 247, 0.28);
  border-radius: 8px;
}

.import-banner-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
}

.import-label {
  color: #e2e8f0;
}

.toggle-link-btn {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  background: transparent;
  border: none;
  color: #c084fc;
  font-size: 0.78rem;
  cursor: pointer;
  padding: 2px 6px;
  border-radius: 4px;
}

.toggle-link-btn:hover {
  background: rgba(168, 85, 247, 0.12);
}

.file-upload-row {
  display: flex;
  align-items: center;
  gap: 12px;
}

.upload-btn-full {
  flex-grow: 1;
  padding: 9px 16px;
  font-size: 0.85rem;
  cursor: pointer;
  justify-content: center;
  background: rgba(168, 85, 247, 0.08);
  border-color: rgba(168, 85, 247, 0.35);
  color: #d8b4fe;
}

.upload-btn-full:hover {
  background: var(--accent-bg);
  border-color: var(--accent);
  color: #ffffff;
}

.upload-btn-full.has-file {
  background: rgba(16, 185, 129, 0.08);
  border-color: rgba(16, 185, 129, 0.35);
  color: #34d399;
}

.imported-summary-bar {
  font-size: 0.8rem;
  color: #34d399;
  line-height: 1.45;
  padding: 6px 10px;
  border-radius: 6px;
  background: rgba(16, 185, 129, 0.08);
  border: 1px solid rgba(16, 185, 129, 0.22);
}

.last-month-collapse {
  margin-top: 4px;
}

/* 7 项头部信息自适应网格 */
.header-fields-grid {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 14px 18px;
}

@media (max-width: 1200px) {
  .header-fields-grid {
    grid-template-columns: repeat(3, minmax(0, 1fr));
  }
}

@media (max-width: 768px) {
  .header-fields-grid {
    grid-template-columns: 1fr;
  }
}

.form-group {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.field-label {
  font-size: 0.8rem;
  font-weight: 700;
  color: var(--text-h);
}

.work-content-group {
  gap: 8px;
}

.work-label-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
}

.large-label {
  font-size: 0.875rem;
  color: #c084fc;
}

.line-preview-pill {
  font-size: 0.76rem;
  padding: 4px 10px;
  border-radius: 20px;
  background: rgba(148, 163, 184, 0.1);
  border: 1px solid rgba(148, 163, 184, 0.25);
  color: #cbd5e1;
}

.line-preview-pill.active {
  background: rgba(99, 102, 241, 0.14);
  border-color: rgba(129, 140, 248, 0.35);
  color: #a5b4fc;
}

.form-control {
  background: rgba(255, 255, 255, 0.04);
  border: 1px solid var(--border);
  color: var(--text-h);
  padding: 9px 12px;
  border-radius: 6px;
  font-size: 0.88rem;
  outline: none;
  transition: all 0.2s;
  box-sizing: border-box;
  width: 100%;
}

.form-control:focus {
  border-color: var(--accent);
  box-shadow: 0 0 0 3px var(--accent-bg);
  background: rgba(255, 255, 255, 0.06);
}

.textarea {
  font-family: inherit;
  resize: vertical;
  line-height: 1.55;
}

.large-textarea {
  font-size: 0.92rem;
  padding: 13px 14px;
}

/* 生成偏好控制栏 */
.preferences-box {
  border: 1px solid var(--border);
  border-radius: 8px;
  background: rgba(15, 23, 42, 0.35);
  overflow: hidden;
}

.preferences-toggle {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 10px 14px;
  background: transparent;
  border: none;
  color: #cbd5e1;
  font-size: 0.82rem;
  font-weight: 600;
  cursor: pointer;
}

.preferences-toggle:hover {
  background: rgba(255, 255, 255, 0.03);
  color: #f8fafc;
}

.toggle-arrow {
  margin-left: auto;
}

.preferences-body {
  display: flex;
  align-items: flex-end;
  gap: 16px;
  flex-wrap: wrap;
  padding: 12px 14px 14px;
  border-top: 1px solid var(--border);
}

.pref-item {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.pref-item-grow {
  flex: 1;
  min-width: 240px;
}

.pref-label {
  font-size: 0.75rem;
  font-weight: 600;
  color: #94a3b8;
}

.segmented-group {
  display: inline-flex;
  background: rgba(255, 255, 255, 0.04);
  border: 1px solid var(--border);
  border-radius: 6px;
  padding: 2px;
  gap: 2px;
}

.seg-btn {
  border: none;
  background: transparent;
  color: #94a3b8;
  font-size: 0.78rem;
  font-weight: 600;
  padding: 6px 12px;
  border-radius: 5px;
  cursor: pointer;
  transition: all 0.2s;
}

.seg-btn.active {
  background: linear-gradient(135deg, #a855f7 0%, #6366f1 100%);
  color: #ffffff;
}

.seg-btn:hover:not(.active):not(:disabled) {
  color: #f8fafc;
  background: rgba(255, 255, 255, 0.06);
}

.pref-select,
.pref-input {
  background: rgba(255, 255, 255, 0.04);
  border: 1px solid var(--border);
  color: #f8fafc;
  padding: 7px 10px;
  border-radius: 6px;
  font-size: 0.82rem;
  outline: none;
}

.pref-select option {
  background: #1e293b;
  color: #f8fafc;
}

.pref-select:focus,
.pref-input:focus {
  border-color: var(--accent);
}

.panel-actions {
  display: flex;
  justify-content: flex-end;
  gap: 12px;
  margin-top: 4px;
  border-top: 1px solid var(--border);
  padding-top: 16px;
  flex-wrap: wrap;
}

.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 8px;
  font-size: 0.9rem;
  font-weight: 600;
  padding: 8px 18px;
  border-radius: 8px;
  cursor: pointer;
  border: 1px solid rgba(255, 255, 255, 0.08);
  transition: all 0.2s ease;
  background: rgba(255, 255, 255, 0.03);
  color: var(--text-h);
}

.btn-lg {
  padding: 10px 22px;
  font-size: 0.9rem;
}

.btn-primary {
  background: linear-gradient(135deg, #a855f7 0%, #6366f1 100%);
  color: #ffffff;
  border-color: rgba(255, 255, 255, 0.15);
  box-shadow: 0 4px 14px rgba(168, 85, 247, 0.25);
}

.btn-primary:hover:not(:disabled) {
  transform: translateY(-1px);
  box-shadow: 0 6px 20px rgba(168, 85, 247, 0.4);
}

.btn-primary:disabled {
  opacity: 0.4;
  cursor: not-allowed;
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

.btn-outline:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

.text-danger {
  color: #ef4444;
}

.btn-outline.text-danger:hover:not(:disabled) {
  border-color: rgba(239, 68, 68, 0.5);
  background: rgba(239, 68, 68, 0.08);
  color: #ef4444;
}

.animate-spin {
  animation: spin 1s linear infinite;
}

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}
</style>
