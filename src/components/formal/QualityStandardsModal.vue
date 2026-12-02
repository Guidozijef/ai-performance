<script setup lang="ts">
/**
 * @fileoverview 绩效质量标准库管理弹窗组件。
 * 职责：展示系统默认与自定义融合后的生效标准库清单，支持搜索过滤、模板下载、拖拽/选择上传自定义标准库及恢复默认。
 * 遵循 Vue 3 最佳实践（Props Down / Events Up、shallowRef、Teleport）与 Google TS 编码标准。
 */

import { computed, shallowRef } from "vue";
import type { QualityStandardItem } from "../../utils/excelHelper";
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileUp,
  Info,
  RotateCcw,
  Search,
  Target,
  Upload,
  X,
} from "lucide-vue-next";

interface Props {
  /** 是否显示弹窗 */
  open: boolean;
  /** 当前生效的质量标准库完整列表 */
  standards: QualityStandardItem[];
  /** 系统预置标准条目数 */
  defaultCount: number;
  /** 用户自定义标准条目数 */
  customCount: number;
  /** 当前已加载的自定义标准库文件名 */
  customFileName: string;
  /** 上传或解析错误提示 */
  uploadError: string;
  /** 是否正在解析上传的文件 */
  isUploading: boolean;
}

interface Emits {
  close: [];
  uploadFile: [file: File];
  downloadTemplate: [];
  resetDefault: [];
}

const props = defineProps<Props>();
const emit = defineEmits<Emits>();

// 弹窗内实时搜索过滤关键词（原始字符串使用 shallowRef）
const searchQuery = shallowRef("");

/** 过滤后的标准库清单 */
const filteredStandards = computed(() => {
  const query = searchQuery.value.trim().toLowerCase();
  if (!query) {
    return props.standards;
  }
  return props.standards.filter(
    (item) =>
      item.categoryType.toLowerCase().includes(query) ||
      item.qualityTarget.toLowerCase().includes(query) ||
      item.qualityStandard.toLowerCase().includes(query),
  );
});

/** 处理文件选择器变更 */
function onFileInputChange(event: Event): void {
  const target = event.target as HTMLInputElement;
  const file = target.files?.[0];
  if (file) {
    emit("uploadFile", file);
  }
  target.value = "";
}

/** 处理拖拽文件释放 */
function onFileDrop(event: DragEvent): void {
  event.preventDefault();
  const file = event.dataTransfer?.files?.[0];
  if (file) {
    emit("uploadFile", file);
  }
}
</script>

<template>
  <Teleport to="body">
    <div
      v-if="props.open"
      class="modal-mask standards-modal-mask"
      @click.self="emit('close')"
      @wheel.self.prevent
      @touchmove.self.prevent
    >
      <div class="modal-container glass-card standards-modal-container" @wheel.stop>
        <!-- 弹窗头部 -->
        <div class="modal-header">
          <div class="modal-header-title">
            <Target class="modal-title-icon" :size="22" />
            <div>
              <h3 class="modal-title-heading">绩效质量标准库配置与管理</h3>
              <p class="modal-header-desc">
                支持下载官方规范模板、上传自定义标准库，并与系统默认库智能融合生效
              </p>
            </div>
          </div>
          <button type="button" class="btn-icon-close" title="关闭弹窗 (Esc)" @click="emit('close')">
            <X :size="20" />
          </button>
        </div>

        <!-- 弹窗内容主体 -->
        <div class="modal-body standards-modal-body">
          <!-- 状态概览看板 -->
          <div class="standards-stats-bar">
            <div class="stat-pill">
              <span class="pill-label">系统预置条目</span>
              <span class="pill-value">{{ props.defaultCount }} 条</span>
            </div>
            <div class="stat-pill" :class="{ 'pill-active': props.customCount > 0 }">
              <span class="pill-label">自定义已融合</span>
              <span class="pill-value">{{ props.customCount }} 条</span>
            </div>
            <div class="stat-pill pill-total">
              <span class="pill-label">当前生效总数</span>
              <span class="pill-value highlight">{{ props.standards.length }} 条</span>
            </div>
            <div v-if="props.customCount > 0" class="standards-reset-wrap">
              <button
                type="button"
                class="btn btn-outline btn-xs-reset"
                title="清除自定义上传，还原为纯系统预置标准库"
                @click="emit('resetDefault')"
              >
                <RotateCcw :size="13" />
                <span>恢复系统默认</span>
              </button>
            </div>
          </div>

          <!-- 自定义库已激活横幅提示 -->
          <div v-if="props.customFileName" class="custom-active-banner">
            <CheckCircle2 :size="16" class="banner-icon" />
            <span>
              当前已融合自定义文件：<strong>{{ props.customFileName }}</strong>（同名分类优先覆盖，新增分类自动合流）。
            </span>
          </div>

          <!-- 操作卡片网格：下载模板 vs 上传文件 -->
          <div class="standards-actions-grid">
            <div class="action-card">
              <div class="card-icon-wrap template-icon">
                <FileSpreadsheet :size="24" />
              </div>
              <div class="card-text">
                <h4 class="card-text-title">下载质量标准库模板</h4>
                <p class="card-text-desc">包含 [序号、类型、质量目标、质量标准扣分细则] 的标准 4 列规范 Excel 模板。</p>
              </div>
              <button
                type="button"
                class="btn btn-outline btn-download-template"
                @click="emit('downloadTemplate')"
              >
                <Download :size="15" />
                <span>下载标准库模板 (.xlsx)</span>
              </button>
            </div>

            <div class="action-card upload-card" @dragover.prevent @drop="onFileDrop">
              <div class="card-icon-wrap upload-icon">
                <FileUp :size="24" />
              </div>
              <div class="card-text">
                <h4 class="card-text-title">上传自定义质量标准库</h4>
                <p class="card-text-desc">支持拖拽或选择 .xlsx 文件，相同类型将智能覆盖扣分细则，新增类型自动合流。</p>
              </div>
              <label class="btn btn-primary btn-upload-standards" :class="{ disabled: props.isUploading }">
                <input
                  type="file"
                  accept=".xlsx"
                  class="hidden-input"
                  :disabled="props.isUploading"
                  @change="onFileInputChange"
                />
                <Upload :size="15" />
                <span>{{ props.isUploading ? "正在解析导入..." : "选择文件上传 (.xlsx)" }}</span>
              </label>
            </div>
          </div>

          <!-- 上传错误警告 -->
          <div v-if="props.uploadError" class="validation-warning standards-warning">
            <AlertTriangle :size="18" class="warning-icon" />
            <span>{{ props.uploadError }}</span>
          </div>

          <!-- 当前生效规则实时预览区 -->
          <div class="standards-preview-section">
            <div class="preview-header">
              <div class="preview-title">
                <h4 class="preview-title-heading">
                  当前生效标准细则清单 ({{ filteredStandards.length }}/{{ props.standards.length }})
                </h4>
                <span class="preview-hint">AI 绩效推导时将 100% 优先按以下扣分细则与目标执行对齐，并自动替换历史日期占位</span>
              </div>
              <div class="preview-search">
                <Search :size="14" class="search-icon" />
                <input
                  v-model="searchQuery"
                  type="text"
                  placeholder="搜索分类类型或标准关键词..."
                  class="search-input"
                />
              </div>
            </div>

            <div class="standards-table-wrapper">
              <table class="standards-table">
                <thead>
                  <tr>
                    <th class="col-std-seq">序号</th>
                    <th class="col-std-cat">业务类型 / 分类</th>
                    <th class="col-std-src">来源</th>
                    <th class="col-std-target">质量目标</th>
                    <th>质量标准（违规扣分细则）</th>
                  </tr>
                </thead>
                <tbody>
                  <tr v-if="filteredStandards.length === 0">
                    <td colspan="5" class="table-empty">
                      未找到符合 "{{ searchQuery }}" 的标准规范条目
                    </td>
                  </tr>
                  <tr
                    v-for="(item, idx) in filteredStandards"
                    :key="`${item.categoryType}-${idx}`"
                    :class="{ 'row-custom': item.isCustom }"
                  >
                    <td class="text-center font-mono">{{ idx + 1 }}</td>
                    <td class="category-cell">{{ item.categoryType }}</td>
                    <td>
                      <span class="source-badge" :class="item.isCustom ? 'badge-custom' : 'badge-default'">
                        {{ item.isCustom ? "用户自定义" : "系统默认" }}
                      </span>
                    </td>
                    <td class="pre-cell">{{ item.qualityTarget }}</td>
                    <td class="pre-cell highlight-deduct">{{ item.qualityStandard }}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        </div>

        <!-- 弹窗底部 -->
        <div class="modal-footer standards-modal-footer">
          <div class="footer-tip">
            <Info :size="14" class="footer-tip-icon" />
            <span>提示：修改或上传新标准库后，无需刷新页面，点击「重新智能推导」或在表格行内快捷套用即可立即生效。</span>
          </div>
          <button type="button" class="btn btn-outline" @click="emit('close')">完成并关闭</button>
        </div>
      </div>
    </div>
  </Teleport>
</template>

<style scoped>
:global(body.modal-scroll-locked) {
  overflow: hidden !important;
  overscroll-behavior: none !important;
  touch-action: none !important;
}

.hidden-input {
  display: none;
}

.modal-mask {
  position: fixed;
  inset: 0;
  width: 100vw;
  height: 100vh;
  background: rgba(0, 0, 0, 0.72);
  backdrop-filter: blur(10px);
  -webkit-backdrop-filter: blur(10px);
  z-index: 99999;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 20px;
  box-sizing: border-box;
  overscroll-behavior: contain;
}

.standards-modal-container {
  width: 1020px;
  max-width: 95vw;
  max-height: 90vh;
  background: #111827;
  border: 1px solid rgba(255, 255, 255, 0.12);
  border-radius: 16px;
  box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.75);
  display: flex;
  flex-direction: column;
  overflow: hidden;
  overscroll-behavior: contain;
  animation: modalScaleIn 0.25s cubic-bezier(0.16, 1, 0.3, 1);
}

@keyframes modalScaleIn {
  from {
    opacity: 0;
    transform: scale(0.95) translateY(10px);
  }
  to {
    opacity: 1;
    transform: scale(1) translateY(0);
  }
}

.modal-header {
  padding: 18px 24px;
  border-bottom: 1px solid rgba(255, 255, 255, 0.08);
  display: flex;
  align-items: center;
  justify-content: space-between;
  background: rgba(255, 255, 255, 0.02);
}

.modal-header-title {
  display: flex;
  align-items: center;
  gap: 12px;
}

.modal-title-icon {
  color: var(--accent);
  flex-shrink: 0;
}

.modal-title-heading {
  margin: 0;
  font-size: 1.15rem;
  font-weight: 600;
  color: #f8fafc;
}

.modal-header-desc {
  margin: 4px 0 0;
  font-size: 0.8rem;
  color: #94a3b8;
}

.btn-icon-close {
  background: transparent;
  border: none;
  color: #94a3b8;
  cursor: pointer;
  padding: 6px;
  border-radius: 8px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  transition: all 0.2s;
}

.btn-icon-close:hover {
  background: rgba(255, 255, 255, 0.1);
  color: #f8fafc;
}

.standards-modal-body {
  padding: 20px 24px;
  overflow-y: auto;
  overscroll-behavior: contain;
  display: flex;
  flex-direction: column;
  gap: 16px;
  max-height: calc(90vh - 150px);
}

.standards-stats-bar {
  display: flex;
  align-items: center;
  gap: 12px;
  flex-wrap: wrap;
  padding: 12px 16px;
  background: rgba(255, 255, 255, 0.03);
  border: 1px solid rgba(255, 255, 255, 0.08);
  border-radius: 10px;
}

.stat-pill {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 6px 12px;
  background: rgba(255, 255, 255, 0.04);
  border: 1px solid rgba(255, 255, 255, 0.06);
  border-radius: 6px;
  font-size: 0.825rem;
}

.stat-pill.pill-active {
  background: rgba(16, 185, 129, 0.1);
  border-color: rgba(16, 185, 129, 0.3);
  color: #34d399;
}

.stat-pill.pill-total {
  background: rgba(99, 102, 241, 0.12);
  border-color: rgba(99, 102, 241, 0.3);
}

.pill-label {
  color: #94a3b8;
}

.pill-value {
  font-weight: 600;
  color: #f1f5f9;
}

.pill-value.highlight {
  color: #818cf8;
}

.standards-reset-wrap {
  margin-left: auto;
}

.custom-active-banner {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 16px;
  background: rgba(16, 185, 129, 0.08);
  border: 1px solid rgba(16, 185, 129, 0.25);
  border-radius: 8px;
  font-size: 0.825rem;
  color: #34d399;
}

.banner-icon {
  flex-shrink: 0;
}

.standards-actions-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 16px;
}

.action-card {
  display: flex;
  flex-direction: column;
  gap: 12px;
  padding: 18px;
  background: rgba(255, 255, 255, 0.03);
  border: 1px solid rgba(255, 255, 255, 0.08);
  border-radius: 12px;
  transition: all 0.2s ease;
}

.action-card:hover {
  background: rgba(255, 255, 255, 0.05);
  border-color: rgba(255, 255, 255, 0.15);
}

.upload-card {
  border-style: dashed;
}

.upload-card:hover {
  border-color: var(--accent);
  background: rgba(99, 102, 241, 0.05);
}

.card-icon-wrap {
  width: 44px;
  height: 44px;
  border-radius: 10px;
  display: flex;
  align-items: center;
  justify-content: center;
}

.card-icon-wrap.template-icon {
  background: rgba(16, 185, 129, 0.12);
  color: #10b981;
}

.card-icon-wrap.upload-icon {
  background: rgba(99, 102, 241, 0.12);
  color: #818cf8;
}

.card-text-title {
  margin: 0 0 4px;
  font-size: 0.95rem;
  font-weight: 600;
  color: #f1f5f9;
}

.card-text-desc {
  margin: 0;
  font-size: 0.775rem;
  color: #94a3b8;
  line-height: 1.4;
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

.standards-preview-section {
  display: flex;
  flex-direction: column;
  gap: 12px;
  margin-top: 4px;
}

.preview-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
}

.preview-title-heading {
  margin: 0;
  font-size: 0.95rem;
  font-weight: 600;
  color: #f1f5f9;
}

.preview-hint {
  font-size: 0.75rem;
  color: #94a3b8;
  display: block;
  margin-top: 2px;
}

.preview-search {
  position: relative;
  width: 260px;
}

.search-icon {
  position: absolute;
  left: 10px;
  top: 50%;
  transform: translateY(-50%);
  color: #64748b;
  pointer-events: none;
}

.search-input {
  width: 100%;
  box-sizing: border-box;
  padding: 6px 12px 6px 30px;
  border-radius: 6px;
  background: rgba(0, 0, 0, 0.3);
  border: 1px solid rgba(255, 255, 255, 0.1);
  color: #f1f5f9;
  font-size: 0.8rem;
  outline: none;
  transition: all 0.2s;
}

.search-input:focus {
  border-color: var(--accent);
  background: rgba(0, 0, 0, 0.4);
}

.standards-table-wrapper {
  max-height: 320px;
  overflow-y: auto;
  overscroll-behavior: contain;
  border: 1px solid rgba(255, 255, 255, 0.08);
  border-radius: 10px;
  background: rgba(0, 0, 0, 0.2);
}

.standards-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 0.8rem;
  text-align: left;
}

.col-std-seq {
  width: 50px;
}
.col-std-cat {
  width: 145px;
}
.col-std-src {
  width: 90px;
}
.col-std-target {
  width: 38%;
}

.standards-table th {
  position: sticky;
  top: 0;
  background: #1e293b;
  padding: 10px 14px;
  font-weight: 600;
  color: #94a3b8;
  border-bottom: 1px solid rgba(255, 255, 255, 0.1);
  z-index: 2;
  white-space: nowrap;
}

.standards-table td {
  padding: 10px 14px;
  border-bottom: 1px solid rgba(255, 255, 255, 0.05);
  vertical-align: top;
  color: #cbd5e1;
  line-height: 1.5;
}

.standards-table tr:hover {
  background: rgba(255, 255, 255, 0.02);
}

.row-custom {
  background: rgba(16, 185, 129, 0.03);
}

.row-custom td:first-child {
  border-left: 3px solid #10b981;
}

.category-cell {
  color: #f1f5f9;
  font-weight: 600;
}

.text-center {
  text-align: center;
}

.source-badge {
  display: inline-block;
  font-size: 0.7rem;
  padding: 2px 7px;
  border-radius: 4px;
  white-space: nowrap;
}

.badge-default {
  background: rgba(148, 163, 184, 0.12);
  color: #94a3b8;
  border: 1px solid rgba(148, 163, 184, 0.2);
}

.badge-custom {
  background: rgba(16, 185, 129, 0.15);
  color: #34d399;
  border: 1px solid rgba(16, 185, 129, 0.35);
  font-weight: 600;
}

.pre-cell {
  white-space: pre-wrap;
  word-break: break-word;
}

.highlight-deduct {
  color: #fcd34d;
}

.table-empty {
  text-align: center;
  padding: 30px !important;
  color: #94a3b8;
}

.standards-modal-footer {
  padding: 14px 24px;
  border-top: 1px solid rgba(255, 255, 255, 0.08);
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  background: rgba(255, 255, 255, 0.02);
}

.footer-tip {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 0.775rem;
  color: #94a3b8;
}

.footer-tip-icon {
  flex-shrink: 0;
  color: var(--accent);
}

.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 8px;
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

.btn-primary {
  background: linear-gradient(135deg, #a855f7 0%, #6366f1 100%);
  color: #ffffff;
  border-color: rgba(255, 255, 255, 0.15);
}

.btn-primary:hover:not(.disabled) {
  transform: translateY(-1px);
  box-shadow: 0 6px 18px rgba(168, 85, 247, 0.35);
}

.btn-outline {
  background: rgba(255, 255, 255, 0.02);
  border-color: var(--border);
  color: var(--text);
}

.btn-outline:hover {
  background: rgba(255, 255, 255, 0.08);
  border-color: rgba(168, 85, 247, 0.5);
  color: var(--text-h);
}

.btn-xs-reset {
  font-size: 0.775rem;
  padding: 4px 10px;
  color: #f87171;
  border-color: rgba(239, 68, 68, 0.3);
}

.btn-xs-reset:hover {
  background: rgba(239, 68, 68, 0.1);
  border-color: rgba(239, 68, 68, 0.5);
  color: #f87171;
}

.btn-download-template,
.btn-upload-standards {
  margin-top: auto;
  font-size: 0.825rem;
}

.btn-upload-standards.disabled {
  opacity: 0.6;
  cursor: not-allowed;
}

@media (max-width: 768px) {
  .standards-actions-grid {
    grid-template-columns: 1fr;
  }
  .preview-header {
    flex-direction: column;
    align-items: stretch;
  }
  .preview-search {
    width: 100%;
  }
  .standards-modal-footer {
    flex-direction: column;
    align-items: stretch;
  }
}
</style>
