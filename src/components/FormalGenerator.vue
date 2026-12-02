<script setup lang="ts">
/**
 * @fileoverview 正式员工绩效智能填报工作台容器组件。
 * 职责：作为组合编排容器，衔接 useFormalGeneration / useQualityStandards 两大 Composable 与
 * FormalEmployeeInputPanel、FormalTaskGrid、QualityStandardsModal 三个专注子组件，
 * 并提供顶部模板/标准库状态条、员工页签切换以及全员批量生成与批量导出控制栏。
 * 遵循 Vue 3 最佳实践与 Google TypeScript 编码标准，包含详细中文注释。
 */

import { computed } from "vue";
import { excelTemplate, formalEmployees, geminiConfig, hasValidAICredentials } from "../store";
import { useFormalGeneration } from "../composables/useFormalGeneration";
import { useQualityStandards } from "../composables/useQualityStandards";
import type { FormalGenerationPreferences } from "../utils/geminiHelper";
import FormalEmployeeInputPanel, { type EditableEmployeeField } from "./formal/FormalEmployeeInputPanel.vue";
import FormalTaskGrid, { type EditableTaskField } from "./formal/FormalTaskGrid.vue";
import QualityStandardsModal from "./formal/QualityStandardsModal.vue";
import {
  AlertTriangle,
  Download,
  FileSpreadsheet,
  Plus,
  RefreshCw,
  Sparkles,
  Square,
  Target,
  Users,
} from "lucide-vue-next";

// 组合标准库与正式员工生成编排 Composable
const standardsStore = useQualityStandards();
const formalGen = useFormalGeneration();

/** 当前是否具备调用 AI 的有效凭据（支持 custom 无 Key 端点） */
const canInvokeAI = computed(() => hasValidAICredentials(geminiConfig));

/** 处理顶部 Excel 模板上传 */
function onTemplateFileChange(event: Event): void {
  const target = event.target as HTMLInputElement;
  const file = target.files?.[0];
  if (file) {
    void formalGen.handleTemplateUpload(file);
  }
  target.value = "";
}

/** 处理子组件发起的员工基础字段更新（保持严格单向数据流） */
function onEmployeeFieldUpdate(field: EditableEmployeeField, value: string): void {
  const emp = formalGen.activeEmployee.value;
  if (!emp) return;
  emp[field] = value;
}

/** 处理生成偏好配置更新 */
function onPreferenceUpdate(patch: Partial<FormalGenerationPreferences>): void {
  Object.assign(formalGen.generationPreferences, patch);
}

/** 处理子组件发起的任务单元格字段更新 */
function onTaskFieldUpdate(index: number, field: EditableTaskField, value: string): void {
  const emp = formalGen.activeEmployee.value;
  if (!emp || !emp.tasks[index]) return;

  if (field === "weight") {
    const trimmed = value.trim();
    if (trimmed === "扣分项" || trimmed.includes("扣分")) {
      emp.tasks[index].weight = trimmed;
    } else if (trimmed !== "" && !isNaN(Number(trimmed))) {
      emp.tasks[index].weight = Number(trimmed);
    } else {
      emp.tasks[index].weight = value;
    }
    return;
  }

  emp.tasks[index][field] = value;
}

/** 处理子组件发起的任务等级变更（同步切换 KPI/CPI 并刷新 Excel 缓存） */
function onTaskLevelChange(index: number, newLevel: string): void {
  const emp = formalGen.activeEmployee.value;
  if (!emp || !emp.tasks[index]) return;
  emp.tasks[index].level = newLevel;
  formalGen.handleTaskLevelChange(emp, index);
}
</script>

<template>
  <div class="glass-card formal-generator">
    <!-- 顶部栏：模板状态、质量标准库入口与全员批量生成快捷入口 -->
    <div class="card-header">
      <FileSpreadsheet class="header-icon" />
      <div class="header-title-group">
        <h2 class="header-title">正式员工绩效智能填报</h2>
        <span v-if="excelTemplate.fileName" class="header-subtitle">({{ excelTemplate.fileName }})</span>
        <button
          type="button"
          class="standards-badge"
          title="点击查看并配置绩效质量标准库（支持上传与模板下载）"
          @click="standardsStore.openModal"
        >
          🎯 质量标准库 ({{ standardsStore.standards.value.length }}条规范
          <span v-if="standardsStore.customStandards.value.length > 0" class="custom-sub-tag"> · 自定义</span>)
        </button>
      </div>

      <div class="header-actions">
        <button
          type="button"
          class="btn btn-outline btn-sm-action"
          title="配置并管理绩效质量标准库"
          @click="standardsStore.openModal"
        >
          <Target :size="14" />
          <span>管理标准库</span>
        </button>

        <span class="template-status-tag" :class="{ ok: Boolean(excelTemplate.buffer) }">
          {{
            excelTemplate.fileName
              ? `已载入: ${excelTemplate.fileName}`
              : formalGen.templateLoadingStatus.value || "未检测到模板"
          }}
        </span>

        <label class="btn btn-outline btn-sm-upload">
          <input type="file" accept=".xlsx" class="hidden-input" @change="onTemplateFileChange" />
          <span>{{ excelTemplate.fileName ? "更换 Excel 模板" : "上传 Excel 模板" }}</span>
        </label>
      </div>
    </div>

    <div class="card-body">
      <!-- 全局前置错误校验警示 -->
      <div v-if="formalGen.validationError.value" class="validation-warning">
        <AlertTriangle :size="20" class="warning-icon" />
        <span>{{ formalGen.validationError.value }}</span>
      </div>

      <!-- 局部操作提示（导入失败、润色提示、取消保留提示等） -->
      <div v-if="formalGen.operationNotice.value" class="operation-notice-bar">
        <span>{{ formalGen.operationNotice.value }}</span>
      </div>

      <!-- 批量推导进行中状态横幅 -->
      <div v-if="formalGen.isGeneratingBatch.value" class="batch-progress-banner">
        <RefreshCw :size="16" class="animate-spin batch-icon" />
        <span class="batch-text">{{ formalGen.batchProgressText.value }}</span>
        <button type="button" class="btn btn-outline btn-xs text-danger" @click="formalGen.stopBatchGeneration">
          <Square :size="12" />
          <span>停止批量推导</span>
        </button>
      </div>

      <!-- 员工选择 Tabs 导航与快捷批量操作 -->
      <div class="employee-tabs-row">
        <div class="employee-tabs">
          <button
            v-for="emp in formalEmployees"
            :key="emp.id"
            type="button"
            class="emp-tab"
            :class="{ active: emp.id === formalGen.activeEmpId.value, success: emp.status === 'success' }"
            @click="formalGen.selectEmployee(emp.id)"
          >
            <Users :size="14" class="tab-icon" />
            <span class="emp-tab-name">{{ emp.name || "新员工" }}</span>
            <span v-if="emp.position" class="emp-tab-pos">({{ emp.position }})</span>
            <span class="emp-tab-badge" :class="emp.status"></span>
          </button>

          <button
            type="button"
            class="emp-tab add-btn"
            :disabled="formalGen.isGeneratingBatch.value"
            @click="formalGen.handleAddEmployee"
          >
            <Plus :size="14" />
            <span>添加新员工</span>
          </button>
        </div>

        <!-- 多人场景下的一键批量生成按钮 -->
        <div v-if="formalEmployees.length > 1" class="tabs-batch-actions">
          <button
            v-if="!formalGen.isGeneratingBatch.value"
            type="button"
            class="btn btn-outline btn-sm-action batch-trigger-btn"
            :disabled="Boolean(formalGen.validationError.value) || formalGen.pendingEmployeeCount.value === 0"
            title="按顺序为所有尚未成功生成的员工一键推导绩效计划表"
            @click="formalGen.generateAllPending(false)"
          >
            <Sparkles :size="14" />
            <span>批量推导待生成员工 ({{ formalGen.pendingEmployeeCount.value }})</span>
          </button>
        </div>
      </div>

      <!-- 核心工作台 1：员工头部信息、上月导入自动回填、解释说明标准库预匹配与本月工作安排输入 -->
      <FormalEmployeeInputPanel
        v-if="formalGen.activeEmployee.value"
        :employee="formalGen.activeEmployee.value"
        :standards="standardsStore.standards.value"
        :preferences="formalGen.generationPreferences"
        :can-generate="canInvokeAI"
        :is-batch-generating="formalGen.isGeneratingBatch.value"
        :can-delete="formalEmployees.length > 1"
        :elapsed-seconds="formalGen.generatingElapsedSeconds.value"
        @update-field="onEmployeeFieldUpdate"
        @commit-header-change="formalGen.updateExcelBuffer(formalGen.activeEmployee.value)"
        @update-preference="onPreferenceUpdate"
        @upload-last-month="(file) => formalGen.importLastMonthExcel(file, formalGen.activeEmployee.value!)"
        @generate="formalGen.generateSingle(formalGen.activeEmployee.value)"
        @cancel="formalGen.cancelGeneration(formalGen.activeEmployee.value)"
        @cancel-and-retry="formalGen.cancelAndRetry(formalGen.activeEmployee.value)"
        @remove="formalGen.handleRemoveActiveEmployee"
      />

      <!-- 核心工作台 2：大屏绩效网格、实时质检、单行 AI 润色与标准库套用 -->
      <FormalTaskGrid
        v-if="formalGen.activeEmployee.value"
        :employee="formalGen.activeEmployee.value"
        :standards="standardsStore.standards.value"
        :audit-report="formalGen.activeAuditReport.value"
        :live-progress="formalGen.liveProgress"
        :elapsed-seconds="formalGen.generatingElapsedSeconds.value"
        :refining-task-index="formalGen.refiningTaskIndex.value"
        :can-undo="formalGen.canUndoActive.value"
        :can-generate="canInvokeAI"
        :is-batch-generating="formalGen.isGeneratingBatch.value"
        @update-task-field="onTaskFieldUpdate"
        @level-change="onTaskLevelChange"
        @commit-cell-change="formalGen.updateExcelBuffer(formalGen.activeEmployee.value)"
        @add-task="formalGen.addTaskRow(formalGen.activeEmployee.value)"
        @remove-task="(idx) => formalGen.removeTaskRow(formalGen.activeEmployee.value!, idx)"
        @auto-balance="formalGen.autoBalanceWeights(formalGen.activeEmployee.value)"
        @undo="formalGen.undoLastTasks(formalGen.activeEmployee.value)"
        @refine-task="(idx, inst) => formalGen.refineSingleTask(formalGen.activeEmployee.value!, idx, inst)"
        @apply-standard="(idx, std) => formalGen.applyStandardToTask(formalGen.activeEmployee.value!, idx, std)"
        @download="formalGen.downloadSingle(formalGen.activeEmployee.value)"
        @cancel="formalGen.cancelGeneration(formalGen.activeEmployee.value)"
        @cancel-and-retry="formalGen.cancelAndRetry(formalGen.activeEmployee.value)"
        @retry-generate="formalGen.generateSingle(formalGen.activeEmployee.value)"
      />

      <!-- 底部全局批量汇总与导出栏 -->
      <div v-if="formalEmployees.length > 0 && formalGen.successEmployeeCount.value > 0" class="footer-actions-bar">
        <div class="left-stats">
          已成功推导
          <strong class="stats-strong">{{ formalGen.successEmployeeCount.value }}</strong>
          / {{ formalEmployees.length }} 份正式绩效计划书
        </div>
        <div class="right-buttons">
          <button
            type="button"
            class="btn btn-outline"
            :disabled="formalGen.isGeneratingBatch.value"
            @click="formalGen.resetAllStatuses"
          >
            <RefreshCw :size="16" />
            <span>重置所有状态</span>
          </button>
          <button
            type="button"
            class="btn btn-primary"
            :disabled="formalGen.isGeneratingBatch.value"
            @click="formalGen.downloadAll"
          >
            <Download :size="16" />
            <span>一键导出全部 Excel</span>
          </button>
        </div>
      </div>
    </div>

    <!-- 质量标准库配置弹窗（Teleport 至 body） -->
    <QualityStandardsModal
      :open="standardsStore.isModalOpen.value"
      :standards="standardsStore.standards.value"
      :default-count="standardsStore.defaultStandards.value.length"
      :custom-count="standardsStore.customStandards.value.length"
      :custom-file-name="standardsStore.customFileName.value"
      :upload-error="standardsStore.uploadError.value"
      :is-uploading="standardsStore.isUploading.value"
      @close="standardsStore.closeModal"
      @upload-file="standardsStore.uploadCustomStandards"
      @download-template="standardsStore.downloadStandardsTemplate"
      @reset-default="standardsStore.resetToDefault"
    />
  </div>
</template>

<style scoped>
.formal-generator {
  animation: fadeIn 0.4s ease-out both;
  width: 100%;
}

.hidden-input {
  display: none;
}

.card-header {
  display: flex;
  align-items: center;
  gap: 12px;
  padding: 14px 18px;
  border-bottom: 1px solid var(--border);
  flex-wrap: wrap;
}

.header-icon {
  color: var(--accent);
}

.header-title-group {
  display: flex;
  align-items: baseline;
  gap: 8px;
  flex-grow: 1;
  flex-wrap: wrap;
}

.header-title {
  margin: 0;
  font-size: 1.25rem;
  font-weight: 600;
  color: var(--text-h);
}

.header-subtitle {
  font-size: 0.85rem;
  color: var(--accent);
  font-weight: 500;
}

.standards-badge {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 0.775rem;
  padding: 4px 10px;
  border-radius: 20px;
  background: rgba(168, 85, 247, 0.15);
  border: 1px solid rgba(168, 85, 247, 0.35);
  color: #c084fc;
  font-weight: 500;
  cursor: pointer;
  transition: all 0.2s ease;
}

.standards-badge:hover {
  background: rgba(168, 85, 247, 0.25);
  border-color: rgba(168, 85, 247, 0.5);
  transform: translateY(-1px);
}

.custom-sub-tag {
  color: #34d399;
  font-weight: 600;
}

.header-actions {
  display: flex;
  align-items: center;
  gap: 10px;
  flex-wrap: wrap;
}

.template-status-tag {
  font-size: 0.775rem;
  padding: 4px 10px;
  border-radius: 4px;
  background: rgba(239, 68, 68, 0.1);
  border: 1px solid rgba(239, 68, 68, 0.3);
  color: #ef4444;
}

.template-status-tag.ok {
  background: rgba(16, 185, 129, 0.1);
  border-color: rgba(16, 185, 129, 0.3);
  color: #10b981;
}

.card-body {
  padding: 16px 14px;
  display: flex;
  flex-direction: column;
  gap: 16px;
}

.validation-warning {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 12px 18px;
  border-radius: 6px;
  background: rgba(239, 68, 68, 0.08);
  border: 1px solid rgba(239, 68, 68, 0.25);
  color: #f87171;
  font-size: 0.875rem;
}

.warning-icon {
  flex-shrink: 0;
}

.operation-notice-bar {
  padding: 10px 14px;
  border-radius: 6px;
  background: rgba(99, 102, 241, 0.1);
  border: 1px solid rgba(99, 102, 241, 0.3);
  color: #c7d2fe;
  font-size: 0.825rem;
  text-align: left;
}

.batch-progress-banner {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 16px;
  border-radius: 8px;
  background: rgba(168, 85, 247, 0.12);
  border: 1px solid rgba(168, 85, 247, 0.35);
  color: #e9d5ff;
  font-size: 0.85rem;
}

.batch-icon {
  color: #c084fc;
}

.batch-text {
  flex: 1;
  text-align: left;
}

.employee-tabs-row {
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
  gap: 12px;
  border-bottom: 2px solid var(--border);
  padding-bottom: 8px;
  flex-wrap: wrap;
}

.employee-tabs {
  display: flex;
  gap: 8px;
  overflow-x: auto;
  flex: 1;
}

.emp-tab {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  border: 1px solid var(--border);
  border-bottom: none;
  background: rgba(255, 255, 255, 0.02);
  color: var(--text);
  padding: 10px 16px;
  font-size: 0.85rem;
  font-weight: 600;
  cursor: pointer;
  border-top-left-radius: 6px;
  border-top-right-radius: 6px;
  transition: all 0.2s ease;
  white-space: nowrap;
}

.emp-tab:hover:not(.active) {
  background: rgba(255, 255, 255, 0.06);
  color: var(--text-h);
}

.emp-tab.active {
  background: var(--bg-gradient);
  border-color: var(--accent-border);
  color: var(--accent);
}

.emp-tab.success {
  border-top: 2px solid rgba(16, 185, 129, 0.55);
}

.emp-tab-pos {
  font-weight: 400;
  font-size: 0.725rem;
  opacity: 0.72;
}

.emp-tab-badge {
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: var(--text);
}

.emp-tab-badge.generating {
  background: var(--accent);
  animation: pulse 1.5s infinite;
}

.emp-tab-badge.success {
  background: #10b981;
}

.emp-tab-badge.error {
  background: #ef4444;
}

.tab-icon {
  opacity: 0.65;
}

.add-btn {
  border: 1px dashed var(--border);
  border-bottom: none;
  background: transparent;
  color: var(--text-h);
}

.add-btn:hover:not(:disabled) {
  border-color: var(--accent);
  color: var(--accent);
  background: var(--accent-bg);
}

.tabs-batch-actions {
  display: flex;
  align-items: center;
}

.batch-trigger-btn {
  color: #d8b4fe;
  border-color: rgba(168, 85, 247, 0.35);
}

.footer-actions-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-top: 1px solid var(--border);
  padding-top: 16px;
  flex-wrap: wrap;
  gap: 12px;
}

.left-stats {
  font-size: 0.85rem;
  color: var(--text);
}

.stats-strong {
  color: var(--text-h);
}

.right-buttons {
  display: flex;
  gap: 10px;
}

.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  font-size: 0.875rem;
  font-weight: 600;
  padding: 8px 16px;
  border-radius: 8px;
  cursor: pointer;
  border: 1px solid rgba(255, 255, 255, 0.08);
  transition: all 0.2s ease;
  background: rgba(255, 255, 255, 0.03);
  color: var(--text-h);
}

.btn-sm-action,
.btn-sm-upload {
  font-size: 0.8rem;
  padding: 6px 12px;
}

.btn-xs {
  font-size: 0.76rem;
  padding: 4px 10px;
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

.text-danger {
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
