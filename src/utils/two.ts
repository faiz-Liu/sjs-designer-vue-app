import * as GC from "@grapecity-software/spread-sheets";
import {
  getCellText,
  findAnchorRow,
  findColumns,
  colIndexToLetter,
  copyRowStyle,
  copyRowSpans,
  copyRowFormulas,
  copyRowStaticValues,
} from "./index";

/** 从"原始数据"Sheet 读取 F-ZK309 的样品结果 */
function readQualityControlData(spread: GC.Spread.Sheets.Workbook): unknown {
  // API: getSheetFromName 获取 Sheet
  const sheet = spread.getSheetFromName("原始数据")!;
  // API: getRowCount 获取总行数
  const rowCount = sheet.getRowCount();
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // F-ZK309 所在行号
  let rowZK309 = -1;
  // 样品结果所在列号
  let colResult = -1;

  for (let r = 0; r < rowCount; r++) {
    for (let c = 0; c < colCount; c++) {
      // 读取单元格文本（去换行）
      const v = getCellText(sheet, r, c);
      // 匹配 F-ZK309 行
      if (v.includes("F-ZK309")) rowZK309 = r;
      // 匹配样品结果列
      if (v.includes("样品结果")) colResult = c;
    }
  }

  if (rowZK309 === -1) throw new Error("原始数据中未找到 F-ZK309");
  if (colResult === -1) throw new Error("原始数据中未找到样品结果列");
  // API: getValue 读取样品结果值
  return sheet.getValue(rowZK309, colResult);
}

/** 将质控样数据写入"质控结果"Sheet 的"质控样检查"区域 */
function writeQualityControlData(
  spread: GC.Spread.Sheets.Workbook,
  measuredValue: unknown,
): void {
  // API: getSheetFromName 获取质控结果 Sheet
  const sheet = spread.getSheetFromName("质控结果")!;
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 在第 0 列查找"质控样检查"锚点行
  const anchorRow = findAnchorRow(sheet, "质控样检查");
  if (anchorRow === -1) throw new Error("质控结果中未找到质控样检查");

  // 锚点行下一行是表头行
  const headerRow = anchorRow + 1;
  // 扫描表头行匹配各列
  const cols = findColumns(sheet, headerRow, [
    "质控样编号", "质控样有效期", "质控样测定值", "质控样标准值",
    "不确定度", "单位", "是否合格",
  ]);

  const colSampleId = cols["质控样编号"]!;
  const colValidity = cols["质控样有效期"]!;
  const colMeasured = cols["质控样测定值"]!;
  const colStandard = cols["质控样标准值"]!;
  const colUncertainty = cols["不确定度"]!;
  const colUnit = cols["单位"]!;
  const colQualified = cols["是否合格"]!;

  if (colSampleId === -1) throw new Error("质控结果中未找到质控样编号列");
  if (colMeasured === -1) throw new Error("质控结果中未找到质控样测定值列");
  if (colUncertainty === -1) throw new Error("质控结果中未找到不确定度列");
  if (colQualified === -1) throw new Error("质控结果中未找到是否合格列");

  // 固定值列：质控样有效期、单位（直接复制）
  const staticValueCols = [colValidity, colUnit].filter((c) => c !== -1);
  // 公式列：是否合格（复制时需调整行号）
  const formulaCols = [colQualified].filter((c) => c !== -1);

  // 模板行（已有第一行数据，保持不动）
  const templateRow = headerRow + 1;
  // 新数据写入行
  const destRow = templateRow + 1;

  // API: suspendPaint 暂停渲染
  spread.suspendPaint();
  try {
    // API: addRows 插入 1 行
    sheet.addRows(destRow, 1);
    // API: getRowHeight + setRowHeight 复制行高
    sheet.setRowHeight(destRow, sheet.getRowHeight(templateRow));

    // 逐列复制样式（边框等）
    copyRowStyle(sheet, templateRow, destRow, colCount);
    // 复制合并单元格（质控样有效期等跨 2 列）
    copyRowSpans(sheet, templateRow, destRow);
    // 复制固定值列
    copyRowStaticValues(sheet, templateRow, destRow, staticValueCols);
    // 复制公式列（是否合格）
    copyRowFormulas(sheet, templateRow, destRow, formulaCols);

    // API: setValue 写入质控样编号
    sheet.setValue(destRow, colSampleId, "F-ZK309");
    // API: setValue 写入质控样测定值
    sheet.setValue(destRow, colMeasured, measuredValue);

    // 列索引转 Excel 字母（如 5 → "F"）
    const stdColLetter = colIndexToLetter(colStandard);
    const measuredColLetter = colIndexToLetter(colMeasured);
    // 0-based 转 1-based（SpreadJS 公式行号从 1 开始）
    const formulaRow = destRow + 1;
    // API: setFormula 设置不确定度公式：质控样标准值 - 质控样测定值
    sheet.setFormula(
      destRow,
      colUncertainty,
      `=${stdColLetter}${formulaRow}-${measuredColLetter}${formulaRow}`,
    );
  } finally {
    // API: resumePaint 恢复渲染
    spread.resumePaint();
  }
}

export function qualityControlSampleCheck(
  spread: GC.Spread.Sheets.Workbook,
): void {
  // 先读取原始数据
  const measuredValue = readQualityControlData(spread);
  // 再写入质控结果
  writeQualityControlData(spread, measuredValue);
}
