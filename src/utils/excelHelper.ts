/**
 * @fileoverview Excel 模板读写辅助工具函数。
 * 包含解析 Excel 模板文件、往指定单元格回写数据、保留样式并导出等功能。
 * 遵循 Google TypeScript 编码标准。
 */

import ExcelJS from "exceljs";
import JSZip from "jszip";

/**
 * 单元格映射项定义
 */
export interface CellMapping {
  /** 单元格坐标，例如 "B3" */
  cellRef: string;
  /** 字段的唯一标识符，例如 "employeeName" */
  fieldName: string;
  /** 字段的可读名称，例如 "员工姓名" */
  label: string;
  /** 字段类型：input（用户输入）还是 ai（AI 自动生成） */
  type: "input" | "ai";
  /** 针对 AI 字段的提示说明，指导 AI 该如何生成此项内容 */
  aiInstruction?: string;
}

/**
 * 加载 Excel 文件并返回 ExcelJS Workbook 对象
 *
 * @param file 浏览器上传的文件对象
 * @returns Promise<ExcelJS.Workbook> ExcelJS 工作簿对象
 */
export async function loadWorkbook(file: File): Promise<ExcelJS.Workbook> {
  const workbook = new ExcelJS.Workbook();
  const arrayBuffer = await file.arrayBuffer();
  await workbook.xlsx.load(arrayBuffer);
  return workbook;
}

/**
 * 将数据（键值对）写入 Excel 模板并返回生成的 Excel 文件的 ArrayBuffer。
 * 该操作会在浏览器本地内存中复制并写入，原样保留 Excel 的所有样式、边框、字体及公式。
 *
 * @param templateBuffer 原始 Excel 模板的 ArrayBuffer 二进制流
 * @param data 需要写入的数据，键为单元格坐标（如 "B3"），值为写入的内容（字符串、数字等）
 * @returns Promise<ArrayBuffer> 写入数据后生成的 Excel 文件 ArrayBuffer
 */
export async function writeDataToTemplate(templateBuffer: ArrayBuffer, data: Record<string, string | number>): Promise<ArrayBuffer> {
  // 创建一个新的 Workbook 对象并加载模板
  const workbook = new ExcelJS.Workbook();
  // 必须克隆或直接从 buffer 加载，避免污染原始的 templateBuffer
  await workbook.xlsx.load(templateBuffer.slice(0));

  // 默认对第一个工作表（Sheet）进行操作
  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    throw new Error("未能在上传的 Excel 模板中找到有效的工作表 (Worksheet)。");
  }

  // 遍历数据并回写单元格
  for (const [cellRef, value] of Object.entries(data)) {
    const cell = worksheet.getCell(cellRef);

    // 如果值是合法有限数字，转换为 Number 类型，以便 Excel 正确识别为数值并参与公式计算
    if (typeof value === "string" && value.trim() !== "" && !isNaN(Number(value)) && isFinite(Number(value))) {
      cell.value = Number(value);
    } else if (typeof value === "string") {
      // 安全防护（防公式注入 / Excel Formula Injection）：
      // 若非数字文本以 =, +, -, @ 或前导制表符/回车开头，自动添加单引号转义为纯文本，防止 Excel 打开时误执行危险公式
      cell.value = sanitizeFormulaText(value);
    } else {
      cell.value = value;
    }
  }

  // 重新计算计算公式（ExcelJS 会在导出时重置公式的缓存值，由 Excel 打开时重新计算）
  // 写入 Buffer 并返回
  const buffer = await workbook.xlsx.writeBuffer();
  return buffer as ArrayBuffer;
}

/**
 * 在浏览器中触发下载生成的 Excel 文件
 *
 * @param buffer Excel 文件的二进制 ArrayBuffer
 * @param fileName 导出的文件名，例如 "张三_2026年6月绩效表.xlsx"
 */
export function downloadExcelFile(buffer: ArrayBuffer, fileName: string): void {
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName.endsWith(".xlsx") ? fileName : `${fileName}.xlsx`;
  document.body.appendChild(link);
  link.click();

  // 清理 URL 对象
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

/**
 * 防范 Excel 公式注入（Formula / CSV Injection）：
 * 仅针对通用模板自由文本单元格，将危险前导字符（=, +, -, @, \t, \r）转为安全纯文本。
 *
 * @param rawValue 原始文本值
 * @returns 安全处理后的文本值
 */
function sanitizeFormulaText(rawValue: string): string {
  if (!rawValue) return "";
  const trimmedStart = rawValue.replace(/^\s+/, "");
  if (/^[=+\-@\t\r]/.test(trimmedStart) && isNaN(Number(trimmedStart))) {
    return `'${rawValue}`;
  }
  return rawValue;
}

/**
 * 正式员工绩效表单任务字段定义
 */
export interface PerformanceTask {
  type: string; // 指标类型，如 KPI, CPI
  level: string; // 指标等级，如 重要关键任务
  weight: number | string; // 权重，如 0.3 或 "扣分项"
  category: string; // 所属板块
  description: string; // 解释说明
  time_target: string; // 时间目标
  count_target: string; // 数量目标
  quality_target: string; // 质量目标
  time_standard: string; // 时间标准
  count_standard: string; // 数量标准
  quality_standard: string; // 质量标准
  /** 可选元数据：AI 匹配命中的质量标准库分类名称（仅用于前端审计展示，不写入 Excel） */
  matched_standard?: string;
  /** 可选元数据：质量目标与标准的生成依据来源（standard_library-标准库命中 | last_month_style-承袭上月写法风格 | jx17_quantized-JX1.7四维量化新建，不写入 Excel） */
  quality_source?: "standard_library" | "last_month_style" | "jx17_quantized";
}

/**
 * 正式员工绩效表头部元数据字段定义
 */
export interface FormalHeaderInfo {
  /** 所属公司 (回写到 D2) */
  company?: string;
  /** 被考核人姓名 (回写到 D3) */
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
}

// ============================================================
// 内部辅助：XML 特殊字符转义
// ============================================================
function escapeXml(str: string): string {
  return str.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
}

/**
 * 内部辅助：将一个纯文本字符串添加到 sharedStrings.xml 中（仅当存在不含 <rPr> 富文本覆盖的纯文本条目时才复用），
 * 返回该字符串的索引（从 0 开始）。
 * 说明：拒绝复用携带 <rPr> 富文本样式的旧条目，防止富文本内部字号/颜色覆盖单元格的宋体 10 号规范样式。
 */
function upsertSharedString(ssXml: string, value: string): { index: number; newSsXml: string } {
  // 找到所有 <si>...</si> 条目
  const siMatches = [...ssXml.matchAll(/<si>[\s\S]*?<\/si>/g)];
  for (let i = 0; i < siMatches.length; i++) {
    const si = siMatches[i][0];
    // 关键防护：若旧条目包含 <rPr>（富文本内联字体/颜色/字号），绝不复用，避免破坏目标单元格的宋体 10 号样式
    if (si.includes("<rPr>")) {
      continue;
    }
    const tParts = [...si.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)];
    const existing = tParts
      .map((m) =>
        m[1]
          .replace(/&amp;/g, "&")
          .replace(/&lt;/g, "<")
          .replace(/&gt;/g, ">")
          .replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'"),
      )
      .join("");
    if (existing === value) {
      return { index: i, newSsXml: ssXml };
    }
  }

  // 字符串不存在（或仅有富文本版本）：追加纯净无富文本覆盖的新条目到 </sst> 前
  const newSi = `<si><t xml:space="preserve">${escapeXml(value)}</t></si>`;
  let newSsXml = ssXml.replace(/<\/sst>/, `${newSi}</sst>`);

  // 同步更新 count 和 uniqueCount 属性
  const newIndex = siMatches.length;
  newSsXml = newSsXml.replace(/(<sst[^>]* count=")(\d+)("[^>]* uniqueCount=")(\d+)(")/, (_, p1, _c, p3, _u, p5) => `${p1}${newIndex + 1}${p3}${newIndex + 1}${p5}`);
  return { index: newIndex, newSsXml };
}

/**
 * 默认固定的正式员工绩效表头部元数据常量（与公司正式绩效模板保持一致）
 */
export const DEFAULT_FORMAL_COMPANY = "四川久宏川科技有限公司";
export const DEFAULT_FORMAL_DEPARTMENT = "软件研发部";
export const DEFAULT_FORMAL_EVALUATOR = "李杰、张剑锋";
export const DEFAULT_FORMAL_EVALUATOR_DEPARTMENT = "软件研发部";
export const DEFAULT_FORMAL_EVALUATOR_POSITION = "软件研发部经理、主管";

/**
 * 任务样式解析结果接口
 */
interface TaskResolvedStyles {
  /** 任务行居中对齐单元格样式索引（包含 10号黑色字体、全封闭细边框、居中、自动换行） */
  centerStyleId: number;
  /** 任务行居左对齐单元格样式索引（质量目标与质量标准专用，包含 10号黑色字体、全封闭细边框、居左、自动换行） */
  leftStyleId: number;
  /** 头部信息填写区域样式索引（包含 12号黑色常规字体、全封闭细边框、居中对齐） */
  headerStyleId: number;
  /** 若向 cellXfs 追加了新样式，返回更新后的 styles.xml 文本 */
  newStylesXml?: string;
}

/**
 * 内部辅助：判断某个 OOXML <font> 片段是否为“纯净黑色常规宋体且无主题字体覆盖（无 <scheme>）”的指定字号字体。
 * 说明：若包含 <scheme val="minor"/>，Excel/WPS 会用主题默认字体（如等线/Calibri）覆盖“宋体”，因此必须严格排除。
 *
 * @param fontXml <font>...</font> 内部 XML
 * @param targetSize 目标字号（工作考核项严格为 10，头部填写项为 12）
 * @returns 是否完全符合要求
 */
function isPureBlackSimSunFont(fontXml: string, targetSize: number): boolean {
  if (!fontXml) return false;

  // 1. 严格匹配字体名称为 宋体 / SimSun，且严禁携带 <scheme .../> 主题覆盖标签
  const isSimSun = /<name\s+val="(?:宋体|SimSun)"\s*\/>/i.test(fontXml);
  const hasThemeSchemeOverride = /<scheme\b[^>]*\/>/i.test(fontXml);
  if (!isSimSun || hasThemeSchemeOverride) return false;

  // 2. 严格匹配目标字号（如 sz val="10" 或 "10.0"）
  const sizeRe = new RegExp(`<sz\\s+val="${targetSize}(?:\\.0)?"\\s*\\/>`);
  if (!sizeRe.test(fontXml)) return false;

  // 3. 严禁加粗、斜体或下划线
  if (/<b(?:\s*\/|\s|>)|<i(?:\s*\/|\s|>)|<u(?:\s*\/|\s|>)/i.test(fontXml)) {
    return false;
  }

  // 4. 字体颜色必须为默认黑色（无 <color> 标签、或 rgb="FF000000"、或 theme="1" 无色偏、或 indexed="8"）
  const colorMatch = fontXml.match(/<color\s+([^/>]+?)\/>/i);
  if (colorMatch) {
    const colorAttrs = colorMatch[1];
    const isBlackRgb = /rgb="FF000000"/i.test(colorAttrs);
    const isBlackTheme = /theme="1"/i.test(colorAttrs) && !/tint="/i.test(colorAttrs);
    const isBlackIndexed = /indexed="8"/i.test(colorAttrs);
    const isAutoColor = /auto="1"/i.test(colorAttrs);
    if (!isBlackRgb && !isBlackTheme && !isBlackIndexed && !isAutoColor) {
      return false;
    }
  }

  return true;
}

/**
 * 内部辅助：判断某个 OOXML <border> 片段是否具备四边完整细边框（left/right/top/bottom 均为 style="thin"）。
 *
 * @param borderXml <border>...</border> 内部 XML
 * @returns 是否为标准四边细框
 */
function isPureFourSideThinBorder(borderXml: string): boolean {
  return (
    borderXml.includes('<left style="thin"') &&
    borderXml.includes('<right style="thin"') &&
    borderXml.includes('<top style="thin"') &&
    borderXml.includes('<bottom style="thin"')
  );
}

/**
 * 内部辅助：动态解析并严格保证工作考核项与头部信息样式。
 * 强制规范：
 * 1. 工作考核项全部列严格使用「纯净宋体、10号字、常规不加粗、黑色、无底色填充 (fillId="0")、四边完整细边框 (thin)、垂直居中、自动换行」，
 *    并彻底剔除 <scheme val="minor"/> 防止 Excel/WPS 回落为等线或 Calibri；
 * 2. 质量目标（I列）与质量标准（L列）严格水平居左对齐 (horizontal="left")；
 * 3. 工作考核项其余所有列（A~H、J、K）严格水平居中对齐 (horizontal="center")；
 * 4. 头部填写项（D3/H3/L3/D4/H4/L4）采用纯净宋体 12 号常规黑色居中样式；
 * 5. 若任何模板（含用户上传的自定义模板）缺少上述精确字体、边框或单元格格式，则无损动态注入至 xl/styles.xml，
 *    确保 100% 导出符合企业排版标准。
 *
 * @param stylesXml xl/styles.xml 原始文本
 * @returns TaskResolvedStyles 包含解析出的居中样式 ID、居左样式 ID、头部 12 号样式 ID 与可能更新的 styles.xml
 */
function resolveTaskStyles(stylesXml: string): TaskResolvedStyles {
  const fonts = [...stylesXml.matchAll(/<font>([\s\S]*?)<\/font>/g)].map((m) => m[1]);
  const borders = [...stylesXml.matchAll(/<border[^>]*>([\s\S]*?)<\/border>/g)].map((m) => m[1]);

  // ★ 核心架构防护：仅解析 <cellXfs> 作用域，绝不匹配外部 <cellStyleXfs>，保证 styleId 与单元格 s 属性 1:1 对齐
  const cellXfsMatch = stylesXml.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/);
  const cellXfsInner = cellXfsMatch ? cellXfsMatch[1] : "";
  const cellXfs = [...cellXfsInner.matchAll(/<xf\s+([^>]+?)(?:\/>|>([\s\S]*?)<\/xf>)/gs)];

  let centerStyleId = -1;
  let leftStyleId = -1;
  let headerStyleId = -1;

  for (let i = 0; i < cellXfs.length; i++) {
    const attrs = cellXfs[i][1];
    const inner = cellXfs[i][2] || "";

    const fontIdMatch = attrs.match(/\bfontId="(\d+)"/);
    const borderIdMatch = attrs.match(/\bborderId="(\d+)"/);
    const fillIdMatch = attrs.match(/\bfillId="(\d+)"/);
    if (!fontIdMatch || !borderIdMatch) continue;

    // 仅选用无背景底色填充（fillId="0"）且通用文本格式（numFmtId="0"）的样式，避免误带背景底纹或日期/百分比掩码
    if (fillIdMatch && fillIdMatch[1] !== "0") continue;
    if (!/\bnumFmtId="0"/.test(attrs)) continue;

    const fontId = parseInt(fontIdMatch[1], 10);
    const borderId = parseInt(borderIdMatch[1], 10);
    const font = fonts[fontId] || "";
    const border = borders[borderId] || "";

    // 必须具备完整的四边 thin 细边框
    if (!isPureFourSideThinBorder(border)) continue;

    const hasWrap = inner.includes('wrapText="1"');
    const isVcenter = inner.includes('vertical="center"');
    const isHCenter = inner.includes('horizontal="center"');
    const isHLeft = inner.includes('horizontal="left"');

    // 1. 严格匹配工作考核项样式：纯宋体 10 号黑色常规字体（无 scheme 主题覆盖）+ 自动换行 + 垂直居中
    if (hasWrap && isVcenter && isPureBlackSimSunFont(font, 10)) {
      if (isHCenter && centerStyleId === -1) {
        centerStyleId = i;
      }
      if (isHLeft && leftStyleId === -1) {
        leftStyleId = i;
      }
    }

    // 2. 匹配头部信息填写区样式：纯宋体 12 号黑色常规字体 + 居中对齐
    if (isVcenter && isHCenter && isPureBlackSimSunFont(font, 12)) {
      if (headerStyleId === -1) {
        headerStyleId = i;
      }
    }
  }

  // 3. 兜底合成：若模板缺失纯净宋体 10 号居中/居左或 12 号头部样式，无损追加至 styles.xml
  let newStylesXml: string | undefined = undefined;
  if (centerStyleId === -1 || leftStyleId === -1 || headerStyleId === -1) {
    let workingXml = stylesXml;
    let currentFontsCount = fonts.length;
    let currentBordersCount = borders.length;
    let currentCellXfsCount = cellXfs.length;

    // 3.1 查找或注入纯净宋体 10 号黑色常规字体（不含 <scheme> 标签）
    let simSun10FontId = fonts.findIndex((f) => isPureBlackSimSunFont(f, 10));
    if (simSun10FontId === -1) {
      simSun10FontId = currentFontsCount++;
      const font10Xml = `<font><sz val="10"/><color rgb="FF000000"/><name val="宋体"/><charset val="134"/></font>`;
      workingXml = workingXml.replace(/<\/fonts>/, `${font10Xml}</fonts>`);
      workingXml = workingXml.replace(/(<fonts\b[^>]*\bcount=")(\d+)(")/, (_, p1, c, p3) => `${p1}${parseInt(c, 10) + 1}${p3}`);
    }

    // 3.2 查找或注入纯净宋体 12 号黑色常规字体（用于头部填写区）
    let simSun12FontId = fonts.findIndex((f) => isPureBlackSimSunFont(f, 12));
    if (simSun12FontId === -1) {
      simSun12FontId = currentFontsCount++;
      const font12Xml = `<font><sz val="12"/><color rgb="FF000000"/><name val="宋体"/><charset val="134"/></font>`;
      workingXml = workingXml.replace(/<\/fonts>/, `${font12Xml}</fonts>`);
      workingXml = workingXml.replace(/(<fonts\b[^>]*\bcount=")(\d+)(")/, (_, p1, c, p3) => `${p1}${parseInt(c, 10) + 1}${p3}`);
    }

    // 3.3 查找或注入四边完整细边框
    let thinBorderId = borders.findIndex((b) => isPureFourSideThinBorder(b));
    if (thinBorderId === -1) {
      thinBorderId = currentBordersCount++;
      const thinBorderXml = `<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>`;
      workingXml = workingXml.replace(/<\/borders>/, `${thinBorderXml}</borders>`);
      workingXml = workingXml.replace(/(<borders\b[^>]*\bcount=")(\d+)(")/, (_, p1, c, p3) => `${p1}${parseInt(c, 10) + 1}${p3}`);
    }

    // 3.4 注入缺失的工作考核项居中样式（宋体 10 号、居中、自动换行、全细框）
    if (centerStyleId === -1) {
      centerStyleId = currentCellXfsCount++;
      const centerXml = `<xf numFmtId="0" fontId="${simSun10FontId}" fillId="0" borderId="${thinBorderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>`;
      workingXml = workingXml.replace(/<\/cellXfs>/, `${centerXml}</cellXfs>`);
      workingXml = workingXml.replace(/(<cellXfs\b[^>]*\bcount=")(\d+)(")/, (_, p1, c, p3) => `${p1}${parseInt(c, 10) + 1}${p3}`);
    }

    // 3.5 注入缺失的工作考核项居左样式（质量目标/质量标准专用：宋体 10 号、居左、自动换行、全细框）
    if (leftStyleId === -1) {
      leftStyleId = currentCellXfsCount++;
      const leftXml = `<xf numFmtId="0" fontId="${simSun10FontId}" fillId="0" borderId="${thinBorderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>`;
      workingXml = workingXml.replace(/<\/cellXfs>/, `${leftXml}</cellXfs>`);
      workingXml = workingXml.replace(/(<cellXfs\b[^>]*\bcount=")(\d+)(")/, (_, p1, c, p3) => `${p1}${parseInt(c, 10) + 1}${p3}`);
    }

    // 3.6 注入缺失的头部填写区 12 号宋体居中样式
    if (headerStyleId === -1) {
      headerStyleId = currentCellXfsCount++;
      const headerXml = `<xf numFmtId="0" fontId="${simSun12FontId}" fillId="0" borderId="${thinBorderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>`;
      workingXml = workingXml.replace(/<\/cellXfs>/, `${headerXml}</cellXfs>`);
      workingXml = workingXml.replace(/(<cellXfs\b[^>]*\bcount=")(\d+)(")/, (_, p1, c, p3) => `${p1}${parseInt(c, 10) + 1}${p3}`);
    }

    newStylesXml = workingXml;
  }

  return { centerStyleId, leftStyleId, headerStyleId, newStylesXml };
}

/**
 * 内部辅助：根据任务各项文本内容估算行高。
 * 质量目标、质量标准及解释说明常包含分条换行或较长说明文本，
 * 通过段落换行与估算列宽换行综合计算总行数，确保所有内容完整展示，杜绝上下截断。
 *
 * @param task 单项绩效考核任务
 * @returns 适配的行高数值（单位：pt）
 */
function estimateTaskRowHeight(task: PerformanceTask): number {
  const getLineCount = (text: string | undefined, charsPerLine: number): number => {
    if (!text) return 1;
    const paragraphs = text.split(/\r?\n/);
    let totalLines = 0;
    for (const p of paragraphs) {
      const len = p.trim().length;
      totalLines += Math.max(1, Math.ceil(len / charsPerLine));
    }
    return totalLines;
  };

  // F列 解释说明 (列宽约 31.5, 容纳约 16 个中文字符)
  const linesF = getLineCount(task.description, 16);
  // I列 质量目标 (列宽约 24.1, 容纳约 12 个中文字符)
  const linesI = getLineCount(task.quality_target, 12);
  // L列 质量标准 (列宽约 35.2, 容纳约 18 个中文字符)
  const linesL = getLineCount(task.quality_standard, 18);

  const maxLines = Math.max(1, linesF, linesI, linesL);
  if (maxLines <= 1) return 27;
  if (maxLines === 2) return 45;
  if (maxLines === 3) return 60;
  return Math.min(120, 20 + maxLines * 16);
}

/**
 * 内部辅助：在 sheet XML 中更新指定行的行高并设置 customHeight="1"
 *
 * @param sheetXml sheet 工作表 XML 内容
 * @param rn 行号，如 10
 * @param height 目标行高
 * @returns 更新后的 sheet XML
 */
function updateRowHeight(sheetXml: string, rn: number, height: number): string {
  const rowRegex = new RegExp(`<row r="${rn}"([^>]*)>`);
  return sheetXml.replace(rowRegex, (_match, attrs) => {
    // 关键修复：必须使用单词边界 \b 防止误伤 customHeight 内部的 ht=" 字符串导致生成畸形 customHeig 属性损坏 Excel
    const cleanAttrs = attrs
      .replace(/\s*\bht="[^"]*"/g, "")
      .replace(/\s*\bcustomHeight="[^"]*"/g, "")
      .trim();
    const prefix = cleanAttrs ? ` ${cleanAttrs}` : "";
    return `<row r="${rn}"${prefix} ht="${height}" customHeight="1">`;
  });
}

/**
 * 内部辅助：在 sheet XML 中将指定单元格设置为字符串（sharedStrings 索引）
 * 并可指定样式索引 s。若未传入 styleId，则完整保留单元格原有的 s 属性，绝不丢失原有格式。
 *
 * @param sheetXml sheet 工作表 XML 内容
 * @param cellRef 单元格坐标，如 "D3"
 * @param strIndex sharedStrings.xml 中的字符串索引
 * @param styleId 可选指定的样式索引，若未传则保留单元格已有样式
 * @returns 替换更新后的 sheet XML 内容
 */
function patchCellStrWithStyle(sheetXml: string, cellRef: string, strIndex: number, styleId?: number): string {
  // 兼容任意属性顺序（如 s/t 互换）及内联富文本/公式节点，杜绝重复插入单元格
  const re = new RegExp(`<c\\s+r="${cellRef}"([^>]*?)(?:\\/>|>[\\s\\S]*?<\\/c>)`, "g");
  let matched = false;
  const result = sheetXml.replace(re, (_, rawAttrs: string) => {
    matched = true;
    const origStyleMatch = rawAttrs.match(/\bs="(\d+)"/);
    const originalStyleId = origStyleMatch ? origStyleMatch[1] : undefined;
    const finalStyleId = styleId !== undefined ? styleId : originalStyleId;
    const sAttr = finalStyleId !== undefined ? ` s="${finalStyleId}"` : "";
    return `<c r="${cellRef}"${sAttr} t="s"><v>${strIndex}</v></c>`;
  });
  if (matched) return result;

  // 兜底防御：若单元格在对应行中完全缺失，安全插入到对应行内（保持列号升序）
  const colMatch = cellRef.match(/^([A-Z]+)(\d+)$/);
  if (!colMatch) return sheetXml;
  const col = colMatch[1];
  const rn = colMatch[2];
  const rowRegex = new RegExp(`(<row r="${rn}"[^>]*>)([\\s\\S]*?)(<\\/row>)`);
  return sheetXml.replace(rowRegex, (_m, openTag, inner, closeTag) => {
    const sAttr = styleId !== undefined ? ` s="${styleId}"` : "";
    const newCellXml = `<c r="${cellRef}"${sAttr} t="s"><v>${strIndex}</v></c>`;
    const cells = [...inner.matchAll(/<c r="([A-Z]+)\d+"[^>]*>[\s\S]*?<\/c>|<c r="([A-Z]+)\d+"[^>]*\/>/g)];
    for (const c of cells) {
      const cCol = c[1] || c[2] || "";
      if (cCol.length > col.length || (cCol.length === col.length && cCol > col)) {
        const idx = inner.indexOf(c[0]);
        return `${openTag}${inner.slice(0, idx)}${newCellXml}${inner.slice(idx)}${closeTag}`;
      }
    }
    return `${openTag}${inner}${newCellXml}${closeTag}`;
  });
}

/**
 * 内部辅助：在 sheet XML 中将指定单元格设置为数字并可指定样式索引 s。
 * 若未传入 styleId，则完整保留单元格原有的 s 属性。
 *
 * @param sheetXml sheet 工作表 XML 内容
 * @param cellRef 单元格坐标，如 "A10"
 * @param num 需要写入的数值
 * @param styleId 可选指定的样式索引
 * @returns 替换更新后的 sheet XML 内容
 */
function patchCellNumWithStyle(sheetXml: string, cellRef: string, num: number, styleId?: number): string {
  const re = new RegExp(`<c\\s+r="${cellRef}"([^>]*?)(?:\\/>|>[\\s\\S]*?<\\/c>)`, "g");
  let matched = false;
  const result = sheetXml.replace(re, (_, rawAttrs: string) => {
    matched = true;
    const origStyleMatch = rawAttrs.match(/\bs="(\d+)"/);
    const originalStyleId = origStyleMatch ? origStyleMatch[1] : undefined;
    const finalStyleId = styleId !== undefined ? styleId : originalStyleId;
    const sAttr = finalStyleId !== undefined ? ` s="${finalStyleId}"` : "";
    return `<c r="${cellRef}"${sAttr}><v>${num}</v></c>`;
  });
  if (matched) return result;

  const colMatch = cellRef.match(/^([A-Z]+)(\d+)$/);
  if (!colMatch) return sheetXml;
  const col = colMatch[1];
  const rn = colMatch[2];
  const rowRegex = new RegExp(`(<row r="${rn}"[^>]*>)([\\s\\S]*?)(<\\/row>)`);
  return sheetXml.replace(rowRegex, (_m, openTag, inner, closeTag) => {
    const sAttr = styleId !== undefined ? ` s="${styleId}"` : "";
    const newCellXml = `<c r="${cellRef}"${sAttr}><v>${num}</v></c>`;
    const cells = [...inner.matchAll(/<c r="([A-Z]+)\d+"[^>]*>[\s\S]*?<\/c>|<c r="([A-Z]+)\d+"[^>]*\/>/g)];
    for (const c of cells) {
      const cCol = c[1] || c[2] || "";
      if (cCol.length > col.length || (cCol.length === col.length && cCol > col)) {
        const idx = inner.indexOf(c[0]);
        return `${openTag}${inner.slice(0, idx)}${newCellXml}${inner.slice(idx)}${closeTag}`;
      }
    }
    return `${openTag}${inner}${newCellXml}${closeTag}`;
  });
}

/**
 * 内部辅助：清空单元格内容（变为空单元格，保留样式）
 *
 * @param sheetXml sheet 工作表 XML 内容
 * @param cellRef 单元格坐标，如 "A12"
 * @param styleId 可选指定的样式索引，若未传则保留原有样式
 * @returns 替换更新后的 sheet XML 内容
 */
function patchCellEmpty(sheetXml: string, cellRef: string, styleId?: number): string {
  const re = new RegExp(`<c\\s+r="${cellRef}"([^>]*?)(?:\\/>|>[\\s\\S]*?<\\/c>)`, "g");
  return sheetXml.replace(re, (_, rawAttrs: string) => {
    const origStyleMatch = rawAttrs.match(/\bs="(\d+)"/);
    const originalStyleId = origStyleMatch ? origStyleMatch[1] : undefined;
    const finalStyleId = styleId !== undefined ? styleId : originalStyleId;
    const sAttr = finalStyleId !== undefined ? ` s="${finalStyleId}"` : "";
    return `<c r="${cellRef}"${sAttr}/>`;
  });
}

/**
 * 将正式员工月度绩效任务与头部信息写入用户上传的 Excel 模板。
 *
 * 【核心架构设计准则】：
 * 1. 100% 保留模板原生样式与色彩：不修改 xl/styles.xml，完整保留用户模板的全部主题色、填充与边框；
 * 2. 动态样式采样与继承：动态从模板第 10 行采样各列原始样式 (s 属性)，确保后续所有任务行（含动态插入行与清空行）
 *    各列样式严格统一，杜绝样式硬编码与错位乱序；
 * 3. 头部信息无损回写：回写 D2、D3、H3、L3、D4、H4、L4、D5 时完整继承模板单元格自带样式；
 * 4. 纯净定向修改：仅定位并修改目标工作表与共享字符串表，其余工作表（管理层、说明表等）一概不做任何改动。
 *
 * @param templateBuffer 原始模板文件的 ArrayBuffer
 * @param nameOrInfo 员工姓名或头部信息对象
 * @param positionOrTasks 岗位名称或任务列表
 * @param tasksOrMonth 任务列表或考核月份
 * @param targetMonthOrExtra 考核月份或附加信息
 * @param extraInfo 附加头部信息 (公司、部门、考核人等)
 * @returns Promise<ArrayBuffer> 修改后的 Excel 文件二进制 buffer
 */
export async function writePerformanceToTemplate(templateBuffer: ArrayBuffer, nameOrInfo: string | FormalHeaderInfo, positionOrTasks: string | PerformanceTask[], tasksOrMonth?: PerformanceTask[] | string, targetMonthOrExtra?: string | Partial<FormalHeaderInfo>, extraInfo?: Partial<FormalHeaderInfo>): Promise<ArrayBuffer> {
  // ── 1. 参数归一化 ──
  let name = "";
  let position = "";
  let company = "";
  let department = "";
  let evaluator = "";
  let evaluatorDepartment = "";
  let evaluatorPosition = "";
  let tasks: PerformanceTask[] = [];
  let targetMonth = "";

  if (typeof nameOrInfo === "object" && nameOrInfo !== null) {
    name = nameOrInfo.name || "";
    position = nameOrInfo.position || "";
    company = nameOrInfo.company || "";
    department = nameOrInfo.department || "";
    evaluator = nameOrInfo.evaluator || "";
    evaluatorDepartment = nameOrInfo.evaluatorDepartment || "";
    evaluatorPosition = nameOrInfo.evaluatorPosition || "";
    tasks = (positionOrTasks as PerformanceTask[]) || [];
    targetMonth = (tasksOrMonth as string) || "";
  } else {
    name = nameOrInfo || "";
    position = (positionOrTasks as string) || "";
    tasks = (tasksOrMonth as PerformanceTask[]) || [];
    targetMonth = (targetMonthOrExtra as string) || "";
    if (extraInfo) {
      company = extraInfo.company || "";
      department = extraInfo.department || "";
      evaluator = extraInfo.evaluator || "";
      evaluatorDepartment = extraInfo.evaluatorDepartment || "";
      evaluatorPosition = extraInfo.evaluatorPosition || "";
    }
  }

  // ── 2. 解析年月 ──
  let year = new Date().getFullYear();
  let month = new Date().getMonth() + 1;
  let lastDay = new Date(year, month, 0).getDate();
  if (targetMonth && typeof targetMonth === "string") {
    const parts = targetMonth.split("-");
    if (parts.length === 2) {
      const py = parseInt(parts[0], 10);
      const pm = parseInt(parts[1], 10);
      if (!isNaN(py) && !isNaN(pm)) {
        year = py;
        month = pm;
        lastDay = new Date(year, month, 0).getDate();
      }
    }
  }

  // ── 3. 用 JSZip 加载 xlsx ──
  // 注意：严禁修改 xl/styles.xml，完整保留用户上传模板的所有主题填充色、表格边框与多 Sheet 样式
  const zip = await JSZip.loadAsync(templateBuffer.slice(0));

  // 从 workbook.xml 查找"绩效计划表（基层员工）"对应的 sheet 路径
  const workbookXmlFile = zip.file("xl/workbook.xml");
  if (!workbookXmlFile) throw new Error("模板 Excel 格式异常：找不到 workbook.xml");
  const workbookXml = await workbookXmlFile.async("text");

  const targetSheetName = "绩效计划表（基层员工）";
  let sheetPath = "xl/worksheets/sheet1.xml"; // 默认路径

  // 查找 sheet 的 r:id
  const sheetNodeMatch = workbookXml.match(new RegExp(`<sheet[^>]+name="[^"]*${targetSheetName.replace(/[()（）]/g, '[^"]*')}[^"]*"[^>]+r:id="(rId\\d+)"`));
  if (sheetNodeMatch) {
    const rId = sheetNodeMatch[1];
    const wbRelsFile = zip.file("xl/_rels/workbook.xml.rels");
    if (wbRelsFile) {
      const wbRels = await wbRelsFile.async("text");
      const relMatch = wbRels.match(new RegExp(`<Relationship[^>]+Id="${rId}"[^>]+Target="([^"]+)"`));
      if (relMatch) {
        const target = relMatch[1];
        if (target.startsWith("/xl/")) sheetPath = target.slice(1);
        else if (target.startsWith("worksheets/")) sheetPath = `xl/${target}`;
        else sheetPath = `xl/worksheets/${target}`;
      }
    }
  }

  // ── 4. 读取 XML ──
  const sheetFile = zip.file(sheetPath);
  if (!sheetFile) throw new Error(`找不到工作表：${sheetPath}`);
  let sheetXml = await sheetFile.async("text");

  const ssFile = zip.file("xl/sharedStrings.xml");
  if (!ssFile) throw new Error("找不到 sharedStrings.xml");
  let ssXml = await ssFile.async("text");

  // ── 4.1 动态解析工作考核项与头部信息样式（确保 10/12 号黑色字体、四周边框完整、以及质量目标/标准严格居左） ──
  const stylesFile = zip.file("xl/styles.xml");
  let stylesXml = stylesFile ? await stylesFile.async("text") : "";
  const { centerStyleId, leftStyleId, headerStyleId, newStylesXml } = resolveTaskStyles(stylesXml);
  if (newStylesXml) {
    stylesXml = newStylesXml;
  }

  // 建立列名到样式索引的映射字典：
  // 序号(A)、指标类型(B)、指标等级(C)、权重(D)、所属板块(E)、解释说明(F)、时间目标(G)、数量目标(H)、时间标准(J)、数量标准(K) 严格采用居中样式
  // 质量目标(I)、质量标准(L) 严格采用居左样式
  const taskColStyles: Record<string, number> = {
    A: centerStyleId,
    B: centerStyleId,
    C: centerStyleId,
    D: centerStyleId,
    E: centerStyleId,
    F: centerStyleId, // 解释说明，严格居中对齐
    G: centerStyleId,
    H: centerStyleId,
    I: leftStyleId, // 质量目标，严格居左对齐
    J: centerStyleId,
    K: centerStyleId,
    L: leftStyleId, // 质量标准，严格居左对齐
  };

  // ── 5. 写入字符串到单元格的统一辅助函数 ──
  const writeStr = (cellRef: string, value: string, styleId?: number) => {
    if (!value && value !== "0") return;
    const r = upsertSharedString(ssXml, value);
    ssXml = r.newSsXml;
    sheetXml = patchCellStrWithStyle(sheetXml, cellRef, r.index, styleId);
  };

  // ── 6. 填写头部区域 ──
  // 企业固定信息默认兜底：公司、部门、考核人、考核人部门、考核人岗位
  const finalCompany = (company || "").trim() || DEFAULT_FORMAL_COMPANY;
  const finalDepartment = (department || "").trim() || DEFAULT_FORMAL_DEPARTMENT;
  const finalEvaluator = (evaluator || "").trim() || DEFAULT_FORMAL_EVALUATOR;
  const finalEvaluatorDept = (evaluatorDepartment || "").trim() || DEFAULT_FORMAL_EVALUATOR_DEPARTMENT;
  const finalEvaluatorPos = (evaluatorPosition || "").trim() || DEFAULT_FORMAL_EVALUATOR_POSITION;

  // 动态字段：被考核人姓名与岗位
  const finalName = (name || "").trim() || "杨砚翔";
  const finalPosition = (position || "").trim() || "APP开发工程师";

  // A1：在 sharedStrings 中直接替换月份文字（不改 XML 结构与居中样式）
  {
    const siList = [...ssXml.matchAll(/<si>[\s\S]*?<\/si>/g)];
    if (siList.length > 0) {
      const targetIdx = siList.findIndex((si) => si[0].includes("绩效计划表") || si[0].includes("月"));
      const idxToUpdate = targetIdx >= 0 ? targetIdx : 0;
      const oldSi = siList[idxToUpdate][0];
      const newSi = oldSi.replace(/(<t[^>]*>)([\s\S]*?)(<\/t>)/, (_m, open, text, close) => {
        const newText = text.replace(/^.*?月/, `${month}月`);
        return `${open}${newText}${close}`;
      });
      ssXml = ssXml.replace(oldSi, newSi);
    }
  }

  // 写入头部单元格：
  // D2、D5 继承模板原生样式（模板原生自带 12号字）；
  // D3、H3、L3、D4、H4、L4 安全写入 12号字黑色常规居中规范样式 headerStyleId，确保填写的头部信息内容严格为 12 号字
  writeStr("D2", finalCompany);
  writeStr("D3", finalName, headerStyleId);
  writeStr("H3", finalDepartment, headerStyleId);
  writeStr("L3", finalPosition, headerStyleId);
  writeStr("D4", finalEvaluator, headerStyleId);
  writeStr("H4", finalEvaluatorDept, headerStyleId);
  writeStr("L4", finalEvaluatorPos, headerStyleId);

  // D5：考核周期（模板 D5 原生即为 12号字加粗样式）
  const periodStr = `${year} 年   ${month}   月   1 日 至 ${year} 年   ${month}   月 ${lastDay} 日`;
  writeStr("D5", periodStr);

  // ── 7. 处理任务行 ──
  const N = tasks.length;

  // 7a. 若任务数 > 4，在第 13 行之后插入 N-4 个新行（动态继承统一列样式与统一边框）
  if (N > 4) {
    const insertCount = N - 4;

    const insertedRows: string[] = [];
    for (let k = 0; k < insertCount; k++) {
      const newRn = 14 + k;
      let cellsXml = "";
      for (const col of ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]) {
        const sAttr = taskColStyles[col] !== undefined ? ` s="${taskColStyles[col]}"` : "";
        cellsXml += `<c r="${col}${newRn}"${sAttr}/>`;
      }
      const rowOpenTag = `<row r="${newRn}" customFormat="1" ht="27" customHeight="1" spans="1:12">`;
      insertedRows.push(`${rowOpenTag}${cellsXml}</row>`);
    }

    // 将行 14 及以上的行号全部向后偏移 insertCount（先处理 mergeCell，再处理单元格和行）
    sheetXml = sheetXml.replace(/<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/g, (_match, c1, r1s, c2, r2s) => {
      const r1 = parseInt(r1s, 10);
      const r2 = parseInt(r2s, 10);
      const nr1 = r1 >= 14 ? r1 + insertCount : r1;
      const nr2 = r2 >= 14 ? r2 + insertCount : r2;
      return `<mergeCell ref="${c1}${nr1}:${c2}${nr2}"`;
    });
    sheetXml = sheetXml.replace(/<c r="([A-Z]+)(\d+)"/g, (match, col, rns) => {
      const rn = parseInt(rns, 10);
      return rn >= 14 ? `<c r="${col}${rn + insertCount}"` : match;
    });
    sheetXml = sheetXml.replace(/<row r="(\d+)"/g, (match, rns) => {
      const rn = parseInt(rns, 10);
      return rn >= 14 ? `<row r="${rn + insertCount}"` : match;
    });

    // 在第 13 行 </row> 之后插入新行
    sheetXml = sheetXml.replace(/(<row r="13"[\s\S]*?<\/row>)/, `$1${insertedRows.join("")}`);

    // 同步更新 dimension 坐标范围
    sheetXml = sheetXml.replace(/(<dimension ref="[A-Z]+1:[A-Z]+)(\d+)(")/, (_, p1, lastRow, p3) => {
      const newLastRow = parseInt(lastRow, 10) + insertCount;
      return `${p1}${newLastRow}${p3}`;
    });
  }

  // 7b. 写入各行任务数据（各列严格采用统一黑色样式、全封闭细边框，质量目标与质量标准居左对齐）
  for (let i = 0; i < N; i++) {
    const rn = 10 + i;
    const task = tasks[i];

    // 自适应多行内容计算行高，确保无论是在前 4 行还是超过 4 行的新增行，排版视觉完全一致且不遮挡文字
    const rowHt = estimateTaskRowHeight(task);
    sheetXml = updateRowHeight(sheetXml, rn, rowHt);

    // 序号（A列，数字，居中）
    sheetXml = patchCellNumWithStyle(sheetXml, `A${rn}`, i + 1, taskColStyles["A"]);

    // 指标类型（B列，居中）
    {
      const r = upsertSharedString(ssXml, task.type || "KPI");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `B${rn}`, r.index, taskColStyles["B"]);
    }

    // 指标等级（C列，居中）
    {
      const r = upsertSharedString(ssXml, task.level || "重要关键任务");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `C${rn}`, r.index, taskColStyles["C"]);
    }

    // 权重（D列）：扣分项写入文字，普通百分比写入规范百分比字符串，居中
    const isDeduction = task.weight === "扣分项" || (typeof task.weight === "string" && task.weight.includes("扣分")) || task.category === "市场侧临时新增开发任务" || (task.description && task.description.includes("市场侧临时新增"));

    let weightStr = "25%";
    if (isDeduction) {
      weightStr = "扣分项";
    } else if (typeof task.weight === "string") {
      const clean = task.weight.trim();
      if (clean.includes("%")) {
        weightStr = clean;
      } else {
        const p = parseFloat(clean);
        weightStr = !isNaN(p) ? (p > 1 ? `${p}%` : `${Math.round(p * 100)}%`) : clean;
      }
    } else if (typeof task.weight === "number") {
      const p = task.weight > 1 ? task.weight : Math.round(task.weight * 100);
      weightStr = `${p}%`;
    }
    {
      const r = upsertSharedString(ssXml, weightStr);
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `D${rn}`, r.index, taskColStyles["D"]);
    }

    // 所属板块（E列，居中，安全过滤前缀序号）
    {
      const cleanCat = cleanLeadingIndex(task.category || "/");
      const r = upsertSharedString(ssXml, cleanCat || "/");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `E${rn}`, r.index, taskColStyles["E"]);
    }

    // 解释说明（F列，居中对齐，自动剔除前缀冗余序号）
    {
      const cleanDesc = cleanLeadingIndex(task.description || "");
      const r = upsertSharedString(ssXml, cleanDesc);
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `F${rn}`, r.index, taskColStyles["F"]);
    }

    // 时间目标（G列，居中）
    {
      const r = upsertSharedString(ssXml, task.time_target || "");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `G${rn}`, r.index, taskColStyles["G"]);
    }

    // 数量目标（H列，居中）
    {
      const r = upsertSharedString(ssXml, task.count_target || "/");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `H${rn}`, r.index, taskColStyles["H"]);
    }

    // ★ 质量目标（I列，严格居左对齐）
    {
      const r = upsertSharedString(ssXml, task.quality_target || "");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `I${rn}`, r.index, taskColStyles["I"]);
    }

    // 时间标准（J列，居中）
    {
      const r = upsertSharedString(ssXml, task.time_standard || "");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `J${rn}`, r.index, taskColStyles["J"]);
    }

    // 数量标准（K列，居中）
    {
      const r = upsertSharedString(ssXml, task.count_standard || "/");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `K${rn}`, r.index, taskColStyles["K"]);
    }

    // ★ 质量标准（L列，严格居左对齐）
    {
      const r = upsertSharedString(ssXml, task.quality_standard || "");
      ssXml = r.newSsXml;
      sheetXml = patchCellStrWithStyle(sheetXml, `L${rn}`, r.index, taskColStyles["L"]);
    }
  }

  // 7c. 若任务数 < 4，清空剩余行（使用 taskColStyles 保持与任务行 100% 统一的排版与边框）
  if (N < 4) {
    for (let r = 10 + N; r <= 13; r++) {
      sheetXml = updateRowHeight(sheetXml, r, 27);
      for (const col of ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]) {
        sheetXml = patchCellEmpty(sheetXml, `${col}${r}`, taskColStyles[col]);
      }
    }
  }

  // 7d. 动态更新“工作考核项”后续固定项的连续序号（如临时新增工作、常规类工作、工作态度、工作质量等）
  // 注意：严格只更新工作考核那一块内容的序号，绝不越界修改后续“职能部门考核项”等其它板块的独立序号
  {
    // 1. 确定工作考核项后续固定项的起始行号：
    //    当 N >= 4 时，任务行占据 10 到 (10 + N - 1) 行，后续固定项从 10 + N 行开始；
    //    当 N < 4 时，任务行只占前 N 行，固定项依然从原生第 14 行开始。
    const fixedStartRn = Math.max(14, 10 + N);

    // 2. 动态探测下一个板块“职能部门考核项”所在行号，确保绝对不越界修改非工作考核项的内容
    const siMatches = [...ssXml.matchAll(/<si>[\s\S]*?<\/si>/g)];
    let deptSiIndex = -1;
    for (let idx = 0; idx < siMatches.length; idx++) {
      const rawText = siMatches[idx][0].replace(/<[^>]+>/g, "").trim();
      if (rawText === "职能部门考核项") {
        deptSiIndex = idx;
        break;
      }
    }

    let deptSectionRow = -1;
    if (deptSiIndex !== -1) {
      const deptCellMatch = sheetXml.match(new RegExp(`<c r="[A-Z]+(\\d+)"[^>]*\\bt="s"\\b[^>]*><v>${deptSiIndex}<\\/v><\\/c>`));
      if (deptCellMatch) {
        deptSectionRow = parseInt(deptCellMatch[1], 10);
      }
    }

    // 兜底防御：若模板未通过 sharedString 匹配到，按原有结构公式推导（原生18行偏移 N-4 行后为 14 + N）
    if (deptSectionRow === -1 || deptSectionRow <= fixedStartRn) {
      deptSectionRow = N > 4 ? 14 + N : 18;
    }

    // 3. 严格只更新 [fixedStartRn, deptSectionRow - 1] 区间内的行序号，使其紧接在动态任务的第 N 项之后连续递增
    let currentSeq = N + 1;
    for (let rn = fixedStartRn; rn < deptSectionRow; rn++) {
      sheetXml = patchCellNumWithStyle(sheetXml, `A${rn}`, currentSeq, taskColStyles["A"]);
      currentSeq++;
    }
  }

  // ── 8. 写回 ZIP，生成 ArrayBuffer ──
  zip.file(sheetPath, sheetXml);
  zip.file("xl/sharedStrings.xml", ssXml);
  if (newStylesXml) {
    zip.file("xl/styles.xml", stylesXml);
  }

  const outputBuffer = await zip.generateAsync({
    type: "arraybuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  return outputBuffer;
}

/**
 * 从上月绩效 Excel 导入解析得到的完整结果定义
 */
export interface PerformanceImportResult {
  /** 被考核人姓名 */
  name: string;
  /** 被考核人岗位/职位 */
  position: string;
  /** 所属公司 */
  company?: string;
  /** 被考核人所属部门 */
  department?: string;
  /** 考核人姓名 */
  evaluator?: string;
  /** 考核人所属部门 */
  evaluatorDepartment?: string;
  /** 考核人岗位/职位 */
  evaluatorPosition?: string;
  /** 解析出的上月工作考核任务列表 */
  tasks: PerformanceTask[];
  /** 实际命中的工作表名称 */
  sourceSheetName?: string;
  /** 成功自动识别并提取到的头部字段中文名称列表，用于界面回填反馈 */
  extractedHeaderFields?: string[];
}

/** 视为纯表头标签或无效占位的文本集合，避免把标签误当成字段值回填 */
const HEADER_LABEL_PLACEHOLDER_RE = /^(所属公司|公司名称|公司|被考核人|被考评人|员工姓名|姓名|考核人|考评人|评价人|直接上级|所属部门|部门|岗位|职位|岗位名称|职务|考核周期|\/|-|—|无|待填|请填写)$/;

/**
 * 清洗从表头区域提取到的候选值文本，过滤空白、占位符与纯标签文本。
 *
 * @param raw 原始单元格文本
 * @returns 有效值文本，无效则返回空字符串
 */
function sanitizeHeaderValue(raw: string): string {
  const cleaned = raw.replace(/\u00A0/g, " ").trim();
  if (!cleaned) return "";
  if (HEADER_LABEL_PLACEHOLDER_RE.test(cleaned)) return "";
  // 排除如 "年   月   日至..." 这类空日期模板占位
  if (/^年\s*月\s*日/.test(cleaned)) return "";
  return cleaned;
}

/**
 * 在指定工作表的指定行中，根据标签列号向右穿透合并单元格寻找紧邻的真实值单元格文本。
 * 兼容“标签与值在同一单元格（如 所属公司：XXX）”以及“标签合并多列、值在下一独立合并区”两种常见版式。
 *
 * @param row ExcelJS 行对象
 * @param labelCol 标签所在列号（1-based）
 * @param labelCellText 标签单元格完整文本
 * @param labelPattern 匹配该标签的正则，用于剥离同行内联前缀
 * @param maxCol 扫描最大列数
 * @returns 提取到的有效字段值，未找到返回空字符串
 */
function findValueNextToHeaderLabel(
  row: ExcelJS.Row,
  labelCol: number,
  labelCellText: string,
  labelPattern: RegExp,
  maxCol: number,
): string {
  // 1. 优先检测是否属于“标签：值”同一单元格内联写法（如 "所属公司：四川久宏川科技有限公司"）
  const inlineMatch = labelCellText.match(/[:：]\s*(.+)$/);
  if (inlineMatch && inlineMatch[1]) {
    const inlineVal = sanitizeHeaderValue(inlineMatch[1]);
    if (inlineVal) return inlineVal;
  }

  // 若无冒号但标签后紧跟额外有效文本（且不是其他标签），也尝试剥离标签提取
  const strippedInline = sanitizeHeaderValue(labelCellText.replace(labelPattern, "").replace(/^[:：\s]+/, ""));
  if (strippedInline && strippedInline !== labelCellText.trim()) {
    return strippedInline;
  }

  // 2. 向右扫描，跳过与标签单元格共享同一合并主格 (master) 的列，读取第一个独立有效值
  const labelMasterAddress = row.getCell(labelCol).master.address;
  const maxScanCol = Math.min(maxCol, labelCol + 8);
  for (let c = labelCol + 1; c <= maxScanCol; c++) {
    const candidateCell = row.getCell(c);
    // 跳过仍属于标签合并区域内部的列
    if (candidateCell.master.address === labelMasterAddress) {
      continue;
    }

    const rawText = extractCellText(candidateCell);
    // 如果向右碰到下一个已知的表头标签（如“所属部门”、“岗位”），说明当前字段在表中本身为空，应立即停止扫描
    if (HEADER_LABEL_PLACEHOLDER_RE.test(rawText.replace(/[:：\s]/g, ""))) {
      return "";
    }

    const validVal = sanitizeHeaderValue(rawText);
    if (validVal) {
      return validVal;
    }

    // 读取完紧邻标签右侧的第一个独立值单元格（无论合并几列）后，若该值槽为空则不再跨槽误读下一字段
    const valueSlotMaster = candidateCell.master.address;
    while (c + 1 <= maxScanCol && row.getCell(c + 1).master.address === valueSlotMaster) {
      c++;
    }
    return "";
  }

  return "";
}

/**
 * 从单个工作表中智能提取头部元数据（所属公司、被考核人、部门、岗位/职位、考核人、考核人部门、考核人岗位/职位）。
 * 采用“标签语义扫描 + 合并单元格穿透 + JX1.7 标准坐标兜底”三级策略，兼容多种企业绩效表单版式。
 *
 * @param worksheet ExcelJS 工作表对象
 * @returns 解析出的头部字段集合
 */
function extractHeadersFromWorksheet(worksheet: ExcelJS.Worksheet): {
  company: string;
  name: string;
  department: string;
  position: string;
  evaluator: string;
  evaluatorDepartment: string;
  evaluatorPosition: string;
} {
  let company = "";
  let name = "";
  let department = "";
  let position = "";
  let evaluator = "";
  let evaluatorDepartment = "";
  let evaluatorPosition = "";

  const maxHeaderRow = Math.min(worksheet.rowCount || 12, 12);
  const maxCol = Math.max(worksheet.columnCount || 12, 14);

  // 记录被考核人行号与考核人行号，便于精准区分“被考核人部门/岗位”与“考核人部门/岗位”
  let employeeRowNum = -1;
  let evaluatorRowNum = -1;

  for (let r = 1; r <= maxHeaderRow; r++) {
    const row = worksheet.getRow(r);
    const visitedMasters = new Set<string>();

    // 第一遍扫描当前行，先识别行身份（被考核人行 / 考核人行 / 所属公司行）
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      // 注意：纵向合并单元格（如 JX1.7 中的 G3:G4 "所属部门"、K3:K4 "岗位"）在同行只去重横向合并，
      // 保留第 4 行读取其纵向合并标签的能力！
      const rowMasterKey = `${r}:${cell.master.address}`;
      if (visitedMasters.has(rowMasterKey)) continue;
      visitedMasters.add(rowMasterKey);

      const rawText = extractCellText(cell);
      if (!rawText) continue;
      const compact = rawText.replace(/\s+/g, "");

      if (/^(所属公司|公司名称|公司)(?:[:：]|$)/.test(compact) && !company) {
        company = findValueNextToHeaderLabel(row, c, rawText, /^(所属公司|公司名称|公司)/, maxCol);
      } else if (/^(被考核人|被考评人|员工姓名|姓名)(?:[:：]|$)/.test(compact)) {
        employeeRowNum = r;
        if (!name) {
          name = findValueNextToHeaderLabel(row, c, rawText, /^(被考核人|被考评人|员工姓名|姓名)/, maxCol);
        }
      } else if (/^(考核人|考评人|评价人|直接上级)(?:[:：]|$)/.test(compact) && !compact.includes("被考核") && !compact.includes("被考评")) {
        evaluatorRowNum = r;
        if (!evaluator) {
          evaluator = findValueNextToHeaderLabel(row, c, rawText, /^(考核人|考评人|评价人|直接上级)/, maxCol);
        }
      } else if (/^考核人(?:所属)?部门(?:[:：]|$)/.test(compact) && !evaluatorDepartment) {
        evaluatorDepartment = findValueNextToHeaderLabel(row, c, rawText, /^考核人(?:所属)?部门/, maxCol);
      } else if (/^考核人(?:岗位|职位|职务)(?:[:：]|$)/.test(compact) && !evaluatorPosition) {
        evaluatorPosition = findValueNextToHeaderLabel(row, c, rawText, /^考核人(?:岗位|职位|职务)/, maxCol);
      }
    }

    // 第二遍扫描当前行，按行归属提取“所属部门”与“岗位/职位”
    visitedMasters.clear();
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const rowMasterKey = `${r}:${cell.master.address}`;
      if (visitedMasters.has(rowMasterKey)) continue;
      visitedMasters.add(rowMasterKey);

      const rawText = extractCellText(cell);
      if (!rawText) continue;
      const compact = rawText.replace(/\s+/g, "");

      if (/^(所属部门|部门名称|部门)(?:[:：]|$)/.test(compact)) {
        const val = findValueNextToHeaderLabel(row, c, rawText, /^(所属部门|部门名称|部门)/, maxCol);
        if (val) {
          if (r === evaluatorRowNum) {
            if (!evaluatorDepartment) evaluatorDepartment = val;
          } else if (r === employeeRowNum || !department) {
            department = val;
          } else if (!evaluatorDepartment) {
            evaluatorDepartment = val;
          }
        }
      } else if (/^(岗位名称|岗位|职位名称|职位|职务)(?:[:：]|$)/.test(compact)) {
        const val = findValueNextToHeaderLabel(row, c, rawText, /^(岗位名称|岗位|职位名称|职位|职务)/, maxCol);
        if (val) {
          if (r === evaluatorRowNum) {
            if (!evaluatorPosition) evaluatorPosition = val;
          } else if (r === employeeRowNum || !position) {
            position = val;
          } else if (!evaluatorPosition) {
            evaluatorPosition = val;
          }
        }
      }
    }
  }

  // 坐标兜底：若部分字段未能通过标签定位，回落至公司标准模板 JX1.6/JX1.7 固定单元格坐标，且严格使用 extractCellText 解析 RichText/公式
  if (!company) company = sanitizeHeaderValue(extractCellText(worksheet.getCell("D2")));
  if (!name) name = sanitizeHeaderValue(extractCellText(worksheet.getCell("D3")));
  if (!department) department = sanitizeHeaderValue(extractCellText(worksheet.getCell("H3")));
  if (!position) position = sanitizeHeaderValue(extractCellText(worksheet.getCell("L3")));
  if (!evaluator) evaluator = sanitizeHeaderValue(extractCellText(worksheet.getCell("D4")));
  if (!evaluatorDepartment) evaluatorDepartment = sanitizeHeaderValue(extractCellText(worksheet.getCell("H4")));
  if (!evaluatorPosition) evaluatorPosition = sanitizeHeaderValue(extractCellText(worksheet.getCell("L4")));

  return {
    company,
    name,
    department,
    position,
    evaluator,
    evaluatorDepartment,
    evaluatorPosition,
  };
}

/**
 * 从指定工作表中解析工作考核任务项列表（兼容 RichText 与公式单元格，动态识别表头起始行）。
 *
 * @param worksheet ExcelJS 工作表对象
 * @returns 解析出的任务项数组
 */
function extractTasksFromWorksheet(worksheet: ExcelJS.Worksheet): PerformanceTask[] {
  // 动态探测任务表头行及各列索引（默认兼容 JX1.7 标准列位 1~12）
  let startRowNum = 10;
  let colSeq = 1;
  let colType = 2;
  let colLevel = 3;
  let colWeight = 4;
  let colCategory = 5;
  let colDesc = 6;
  let colTimeTarget = 7;
  let colCountTarget = 8;
  let colQualityTarget = 9;
  let colTimeStd = 10;
  let colCountStd = 11;
  let colQualityStd = 12;

  const maxScan = Math.min(worksheet.rowCount || 15, 15);
  for (let r = 1; r <= maxScan; r++) {
    const row = worksheet.getRow(r);
    let hasTaskHeader = false;
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const txt = extractCellText(cell).replace(/\s+/g, "");
      if (txt === "解释说明" || txt === "质量目标" || txt === "所属板块") {
        hasTaskHeader = true;
      }
      if (txt === "序号") colSeq = colNumber;
      else if (txt === "指标类型") colType = colNumber;
      else if (txt === "指标等级") colLevel = colNumber;
      else if (txt === "权重") colWeight = colNumber;
      else if (txt === "所属板块") colCategory = colNumber;
      else if (txt === "解释说明") colDesc = colNumber;
      else if (txt === "时间目标") colTimeTarget = colNumber;
      else if (txt === "数量目标") colCountTarget = colNumber;
      else if (txt === "质量目标") colQualityTarget = colNumber;
      else if (txt === "时间标准") colTimeStd = colNumber;
      else if (txt === "数量标准") colCountStd = colNumber;
      else if (txt === "质量标准") colQualityStd = colNumber;
    });
    if (hasTaskHeader) {
      startRowNum = r + 1;
      break;
    }
  }

  const tasks: PerformanceTask[] = [];
  let rowNum = startRowNum;
  const maxRowLimit = Math.min(worksheet.rowCount || 60, startRowNum + 40);

  while (rowNum <= maxRowLimit) {
    const row = worksheet.getRow(rowNum);
    const seqVal = extractCellText(row.getCell(colSeq));
    const typeVal = extractCellText(row.getCell(colType));
    const levelVal = extractCellText(row.getCell(colLevel));
    const descVal = extractCellText(row.getCell(colDesc));

    // 如果序号为空，或者指标类型为“固定项”，或进入“职能部门考核项”板块，说明工作考核项已读完
    if (
      !seqVal ||
      typeVal === "固定项" ||
      seqVal.includes("职能部门") ||
      levelVal === "临时新增工作" ||
      levelVal === "常规类工作"
    ) {
      break;
    }

    // 跳过空白模板占位示例行（例如模板原生的“有分类则填写，无分类用/填充”且无实际工作描述）
    const catVal = extractCellText(row.getCell(colCategory));
    if (!descVal && catVal.includes("有分类则填写")) {
      rowNum++;
      continue;
    }

    // 解析权重值并规范化为小数（0~1）或“扣分项”
    let weightVal: number | string = 0.25;
    const rawWeightCell = row.getCell(colWeight);
    const rawWeight = rawWeightCell.value;
    if (typeof rawWeight === "number") {
      weightVal = rawWeight > 1 ? rawWeight / 100 : rawWeight;
    } else if (rawWeight && typeof rawWeight === "object" && "result" in rawWeight && typeof (rawWeight as { result?: unknown }).result === "number") {
      const res = (rawWeight as { result: number }).result;
      weightVal = res > 1 ? res / 100 : res;
    } else {
      const weightText = extractCellText(rawWeightCell);
      if (weightText === "扣分项" || weightText.includes("扣分")) {
        weightVal = "扣分项";
      } else if (weightText) {
        const parsed = parseFloat(weightText.replace("%", ""));
        if (!isNaN(parsed)) {
          weightVal = parsed > 1 ? parsed / 100 : parsed;
        }
      }
    }

    tasks.push({
      type: typeVal || "KPI",
      level: levelVal || "重要关键任务",
      weight: weightVal,
      category: catVal,
      description: descVal,
      time_target: extractCellText(row.getCell(colTimeTarget)),
      count_target: extractCellText(row.getCell(colCountTarget)) || "/",
      quality_target: extractCellText(row.getCell(colQualityTarget)),
      time_standard: extractCellText(row.getCell(colTimeStd)),
      count_standard: extractCellText(row.getCell(colCountStd)) || "/",
      quality_standard: extractCellText(row.getCell(colQualityStd)),
    });

    rowNum++;
  }

  return tasks;
}

/**
 * 从已填写的正式员工绩效 Excel 中智能读取全部头部信息与上月工作考核任务项。
 * 支持多工作表智能择优（优先识别已填写数据的基层/管理层/通用考核表）、RichText/公式安全解析，
 * 以及“标签语义匹配 + 合并单元格穿透 + 坐标兜底”头部自动回填。
 *
 * @param file 历史绩效 Excel 文件
 * @returns Promise<PerformanceImportResult> 解析得到的完整头部信息与任务列表
 */
export async function readPerformanceFromExcel(file: File): Promise<PerformanceImportResult> {
  const workbook = new ExcelJS.Workbook();
  const arrayBuffer = await file.arrayBuffer();
  await workbook.xlsx.load(arrayBuffer);

  if (workbook.worksheets.length === 0) {
    throw new Error("未能在导入的 Excel 中找到有效的工作表 (Worksheet)。");
  }

  // 按业务优先级对候选工作表排序：基层员工计划表 > 管理层计划表 > 通用考核表 > 其余工作表
  const preferredOrder = (name: string): number => {
    if (name.includes("绩效计划表") && name.includes("基层")) return 0;
    if (name.includes("绩效计划表") && name.includes("管理")) return 1;
    if (name.includes("绩效计划表")) return 2;
    if (name.includes("绩效考核表")) return 3;
    return 4;
  };

  const orderedSheets = [...workbook.worksheets].sort(
    (a, b) => preferredOrder(a.name) - preferredOrder(b.name),
  );

  // 评估各候选工作表的数据丰度，挑选真正已填写头部/任务内容的工作表（防止误读空模板页）
  let bestSheet = orderedSheets[0];
  let bestHeaders = extractHeadersFromWorksheet(bestSheet);
  let bestTasks = extractTasksFromWorksheet(bestSheet);
  let bestScore = -1;

  for (const sheet of orderedSheets) {
    // 跳过明显的纯说明/字典类辅助工作表
    if (/分级表|汇总表|加分标准|加分申请|情况说明/.test(sheet.name)) {
      continue;
    }

    const headers = extractHeadersFromWorksheet(sheet);
    const tasks = extractTasksFromWorksheet(sheet);

    const headerFilledCount = [
      headers.company,
      headers.name,
      headers.department,
      headers.position,
      headers.evaluator,
      headers.evaluatorDepartment,
      headers.evaluatorPosition,
    ].filter(Boolean).length;

    // 综合得分：优先选择同时有头部填写与有效任务的工作表，同分保留优先级更高的表
    const priorityBonus = Math.max(0, 4 - preferredOrder(sheet.name));
    const score = headerFilledCount * 10 + tasks.length * 15 + priorityBonus;

    if (score > bestScore) {
      bestScore = score;
      bestSheet = sheet;
      bestHeaders = headers;
      bestTasks = tasks;
    }
  }

  // 记录本次成功识别并可自动回填的头部字段名称，用于界面清晰反馈给用户
  const extractedHeaderFields: string[] = [];
  if (bestHeaders.company) extractedHeaderFields.push("所属公司");
  if (bestHeaders.name) extractedHeaderFields.push("被考核人");
  if (bestHeaders.department) extractedHeaderFields.push("所属部门");
  if (bestHeaders.position) extractedHeaderFields.push("岗位/职位");
  if (bestHeaders.evaluator) extractedHeaderFields.push("考核人");
  if (bestHeaders.evaluatorDepartment) extractedHeaderFields.push("考核人部门");
  if (bestHeaders.evaluatorPosition) extractedHeaderFields.push("考核人职位");

  return {
    name: bestHeaders.name,
    position: bestHeaders.position,
    company: bestHeaders.company || undefined,
    department: bestHeaders.department || undefined,
    evaluator: bestHeaders.evaluator || undefined,
    evaluatorDepartment: bestHeaders.evaluatorDepartment || undefined,
    evaluatorPosition: bestHeaders.evaluatorPosition || undefined,
    tasks: bestTasks,
    sourceSheetName: bestSheet.name,
    extractedHeaderFields,
  };
}

/**
 * 清除文本前缀中多余的序号或列表标点（如 "1. "、"1、"、"(1) "、"① "、"一、"、"- 1. "、"【1】"、"1 " 等）
 * 防止 Excel 单元格在已有 A 列独立序号列的情况下出现内容二次重复编号。
 * 遵循严格白名单与字符集匹配，避免误删如 "V2.1.8"、"100%"、"2024-10-15"、"P0-P3" 等有效业务文本。
 *
 * @param text 待清洗的原始文本
 * @returns 清除前缀序号后的纯净文本内容
 */
export function cleanLeadingIndex(text: string): string {
  if (!text) return "";
  let cleaned = text.trim();
  const leadingIndexRegex = /^([0-9]{1,2}[、.．:：\)）\]】]|[\(（\[【][0-9]{1,2}[\)）\]】]|[①-⑩]|[一二三四五六七八九十]+[、.．]|[-*•·\u2022]|^[0-9]{1,2}\s+)\s*/;
  // 最多清洗 2 次，处理例如 "- 1. xxx" 等复合前缀
  for (let i = 0; i < 2; i++) {
    const next = cleaned.replace(leadingIndexRegex, "").trim();
    if (next === cleaned) break;
    cleaned = next;
  }
  return cleaned;
}

/**
 * 绩效质量标准库条目定义
 */
export interface QualityStandardItem {
  /** 任务/业务类型，如 "功能开发", "系统开发", "测试线上问题处理" */
  categoryType: string;
  /** 对应的质量目标（分条规范） */
  qualityTarget: string;
  /** 对应的质量标准（违规扣分细则） */
  qualityStandard: string;
  /** 是否为用户自定义上传/覆盖的规则条目 */
  isCustom?: boolean;
}

/**
 * 从单元格中安全提取格式化字符串（兼容纯文本、富文本 RichText、数值及公式运算结果）
 *
 * @param cell ExcelJS 单元格对象
 * @returns 规范化后的文本字符串
 */
function extractCellText(cell: ExcelJS.Cell): string {
  if (cell.value === null || cell.value === undefined) {
    return "";
  }
  // 0. 处理 Excel 原生日期对象，转换为规范中文日期格式避免出现冗长英文时间戳
  if (cell.value instanceof Date && !isNaN(cell.value.getTime())) {
    const y = cell.value.getFullYear();
    const m = cell.value.getMonth() + 1;
    const d = cell.value.getDate();
    return `${y}年${m}月${d}日`;
  }
  if (typeof cell.value === "object") {
    // 1. 处理富文本 (RichText) 数组
    if ("richText" in cell.value && Array.isArray((cell.value as any).richText)) {
      return (cell.value as any).richText
        .map((t: { text?: string }) => t.text || "")
        .join("")
        .trim();
    }
    // 2. 处理包含公式计算结果 (result) 的单元格
    if ("result" in cell.value && (cell.value as any).result !== undefined) {
      const res = (cell.value as any).result;
      if (res instanceof Date && !isNaN(res.getTime())) {
        return `${res.getFullYear()}年${res.getMonth() + 1}月${res.getDate()}日`;
      }
      return String(res).trim();
    }
    // 3. 处理包含纯文本属性 (text) 的单元格（如超链接对象）
    if ("text" in cell.value && typeof (cell.value as any).text === "string") {
      return (cell.value as any).text.trim();
    }
  }
  return String(cell.value).trim();
}

/**
 * 解析绩效质量标准库 Excel 文件
 *
 * 支持智能识别表头列索引，兼容 3 列及 4 列标准库模板（解决序号列位移导致扣分细则被丢弃的历史缺陷）。
 *
 * @param buffer 质量标准库 Excel 二进制 ArrayBuffer
 * @param isCustom 是否为用户自定义上传的标准库
 * @returns Promise<QualityStandardItem[]> 解析出的标准条目列表
 */
export async function parseQualityStandards(
  buffer: ArrayBuffer,
  isCustom = false
): Promise<QualityStandardItem[]> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer.slice(0));

  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    return [];
  }

  // 1. 扫描前 5 行，智能动态定位表头所在行及对应列索引
  let headerRow = 1;
  let colCategory = -1;
  let colTarget = -1;
  let colStandard = -1;

  const maxScanRows = Math.min(worksheet.rowCount, 5);
  for (let r = 1; r <= maxScanRows; r++) {
    const row = worksheet.getRow(r);
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const text = extractCellText(cell);
      // 匹配业务类型列
      if (/类型|类别|板块|模块|任务/.test(text) && colCategory === -1) {
        colCategory = colNumber;
      }
      // 匹配质量目标列
      if (/目标/.test(text) && colTarget === -1) {
        colTarget = colNumber;
      }
      // 匹配质量标准/衡量细则/扣分规则列
      if (/标准|衡量|扣分/.test(text) && colStandard === -1) {
        colStandard = colNumber;
      }
    });

    if (colCategory !== -1 && (colTarget !== -1 || colStandard !== -1)) {
      headerRow = r;
      break;
    }
  }

  // 2. 若未通过关键词匹配到表头（例如无表头文件），采用启发式列位置兜底
  if (colCategory === -1 || colTarget === -1 || colStandard === -1) {
    const actualColCount = worksheet.columnCount || worksheet.actualColumnCount || 4;
    if (actualColCount >= 4) {
      // 标准 4 列格式：[1:序号, 2:类型, 3:质量目标, 4:质量标准]
      colCategory = colCategory === -1 ? 2 : colCategory;
      colTarget = colTarget === -1 ? 3 : colTarget;
      colStandard = colStandard === -1 ? 4 : colStandard;
    } else {
      // 简版 3 列格式：[1:类型, 2:质量目标, 3:质量标准]
      colCategory = colCategory === -1 ? 1 : colCategory;
      colTarget = colTarget === -1 ? 2 : colTarget;
      colStandard = colStandard === -1 ? 3 : colStandard;
    }
  }

  const standards: QualityStandardItem[] = [];
  const rowCount = worksheet.rowCount;

  // 3. 从表头下一行开始逐行解析标准规范
  for (let r = headerRow + 1; r <= rowCount; r++) {
    const row = worksheet.getRow(r);
    const categoryType = extractCellText(row.getCell(colCategory));
    const qualityTarget = extractCellText(row.getCell(colTarget));
    const qualityStandard = extractCellText(row.getCell(colStandard));

    // 过滤纯空行，只要包含分类且（具备目标或标准其一）即为有效标准项
    if (categoryType && (qualityTarget || qualityStandard)) {
      standards.push({
        categoryType,
        qualityTarget,
        qualityStandard,
        isCustom,
      });
    }
  }

  return standards;
}
