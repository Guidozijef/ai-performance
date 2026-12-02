/**
 * @fileoverview 绩效质量标准库管理 Composable。
 * 封装系统预置标准库加载、自定义 Excel 标准库上传校验与融合、模板下载、重置及弹窗滚动锁生命周期管理。
 * 遵循 Vue 3 最佳实践与 Google TypeScript 编码标准，包含详细中文注释。
 */

import { onMounted, onUnmounted, readonly, shallowRef, watch } from "vue";
import {
  customQualityStandards,
  customStandardsFileName,
  DEFAULT_STANDARDS_PATH,
  defaultQualityStandards,
  mergeQualityStandards,
  qualityStandards,
  resetQualityStandardsToDefault,
  setDefaultQualityStandards,
} from "../store";
import { parseQualityStandards } from "../utils/excelHelper";

/** 自定义标准库上传大小限制：10MB */
const MAX_STANDARDS_FILE_BYTES = 10 * 1024 * 1024;

/**
 * 绩效质量标准库状态与操作编排 Composable。
 */
export function useQualityStandards() {
  // 弹窗显隐状态（原始布尔值优先使用 shallowRef）
  const isModalOpen = shallowRef(false);
  // 上传解析错误提示
  const uploadError = shallowRef("");
  // 上传中状态
  const isUploading = shallowRef(false);

  /**
   * 自动拉取并解析 public 下的系统默认《绩效质量标准库.xlsx》。
   */
  async function loadDefaultStandards(): Promise<void> {
    if (defaultQualityStandards.value.length > 0) return;
    try {
      const res = await fetch(`${DEFAULT_STANDARDS_PATH}?t=${Date.now()}`);
      if (res.ok) {
        const buf = await res.arrayBuffer();
        const list = await parseQualityStandards(buf, false);
        setDefaultQualityStandards(list);
      }
    } catch (err) {
      console.warn("加载系统默认绩效质量标准库失败:", err);
    }
  }

  /**
   * 校验并解析用户上传的自定义标准库 Excel 文件，成功后与默认库智能合并生效。
   *
   * @param file 用户选中或拖拽的 Excel 文件
   */
  async function uploadCustomStandards(file: File): Promise<void> {
    if (file.size > MAX_STANDARDS_FILE_BYTES) {
      uploadError.value = "上传的标准库文件不能超过 10MB！";
      return;
    }

    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      uploadError.value = "请上传 .xlsx 格式的标准库 Excel 文件！";
      return;
    }

    isUploading.value = true;
    uploadError.value = "";

    try {
      const arrayBuffer = await file.arrayBuffer();
      const customList = await parseQualityStandards(arrayBuffer, true);
      if (customList.length === 0) {
        uploadError.value = "未能从文件中解析出有效的质量标准条目，请确认表头包含[类型/质量目标/质量标准]并参考模板。";
      } else {
        mergeQualityStandards(customList, file.name);
        uploadError.value = "";
      }
    } catch (err: any) {
      console.error("解析自定义质量标准库失败:", err);
      uploadError.value = `解析失败: ${err?.message || "Excel 格式异常，请参照规范模板"}`;
    } finally {
      isUploading.value = false;
    }
  }

  /**
   * 下载官方标准库 Excel 规范模板。
   */
  async function downloadStandardsTemplate(): Promise<void> {
    try {
      const res = await fetch(`${DEFAULT_STANDARDS_PATH}?t=${Date.now()}`);
      if (!res.ok) throw new Error("获取标准库模板文件失败");
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "绩效质量标准库_模板.xlsx";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      console.error("下载标准库模板出错:", err);
      uploadError.value = `下载模板失败: ${err?.message || "请稍后重试"}`;
    }
  }

  /**
   * 清除自定义上传，恢复为纯系统预置默认标准库。
   */
  function resetToDefault(): void {
    resetQualityStandardsToDefault();
    uploadError.value = "";
  }

  function openModal(): void {
    isModalOpen.value = true;
  }

  function closeModal(): void {
    isModalOpen.value = false;
  }

  // 弹窗开启时锁定宿主页面滚动，防范滚动穿透
  watch(isModalOpen, (open) => {
    if (typeof document === "undefined") return;
    if (open) {
      document.body.classList.add("modal-scroll-locked");
    } else {
      document.body.classList.remove("modal-scroll-locked");
    }
  });

  // 监听 Escape 键快捷关闭弹窗
  const handleGlobalKeyDown = (e: KeyboardEvent) => {
    if (e.key === "Escape" && isModalOpen.value) {
      isModalOpen.value = false;
    }
  };

  onMounted(() => {
    void loadDefaultStandards();
    if (typeof window !== "undefined") {
      window.addEventListener("keydown", handleGlobalKeyDown);
    }
  });

  onUnmounted(() => {
    if (typeof document !== "undefined") {
      document.body.classList.remove("modal-scroll-locked");
    }
    if (typeof window !== "undefined") {
      window.removeEventListener("keydown", handleGlobalKeyDown);
    }
  });

  return {
    // 只读或共享响应式状态
    standards: qualityStandards,
    defaultStandards: defaultQualityStandards,
    customStandards: customQualityStandards,
    customFileName: customStandardsFileName,
    isModalOpen: readonly(isModalOpen),
    uploadError: readonly(uploadError),
    isUploading: readonly(isUploading),
    // 显式动作方法
    openModal,
    closeModal,
    uploadCustomStandards,
    downloadStandardsTemplate,
    resetToDefault,
  };
}
