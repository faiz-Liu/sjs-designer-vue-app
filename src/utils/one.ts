import * as GC from "@grapecity-software/spread-sheets";
import {
  getCellText,
  findAnchorRow,
  findColumns,
  copyRowStyle,
  copyRowFormulas,
  copyRowStaticValues,
} from "./index";

interface CalibrationData {
  吸光度: unknown;
  AA0: unknown;
  测得量: unknown;
}

/** 从"原始数据"Sheet 读取校准点4、校准点5 的测量数据 */
function readCalibrationData(spread: GC.Spread.Sheets.Workbook): {
  jiao4: CalibrationData;
  jiao5: CalibrationData;
} {
  // API: getSheetFromName 按名称获取 Sheet
  const sheet = spread.getSheetFromName("原始数据")!;
  // API: getRowCount 获取总行数
  const rowCount = sheet.getRowCount();
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 校准点4、5 所在行号
  let rowJiao4 = -1,
    rowJiao5 = -1;
  // 吸光度、A-A₀、测得量 所在列号
  let colAbs = -1,
    colAA0 = -1,
    colCe = -1;

  for (let r = 0; r < rowCount; r++) {
    for (let c = 0; c < colCount; c++) {
      // 读取单元格文本（去换行）
      const v = getCellText(sheet, r, c);
      // 匹配校准点4 行
      if (v.includes("校准点4")) rowJiao4 = r;
      // 匹配校准点5 行
      if (v.includes("校准点5")) rowJiao5 = r;
      // 匹配吸光度列
      if (v.includes("吸光度(A)")) colAbs = c;
      // 匹配 A-A₀ 列
      if (v.includes("A-A₀")) colAA0 = c;
      // 匹配测得量列
      if (v.includes("测得量(μg)")) colCe = c;
    }
  }

  if (rowJiao4 === -1) throw new Error("原始数据中未找到校准点4");
  if (rowJiao5 === -1) throw new Error("原始数据中未找到校准点5");
  if (colAbs === -1) throw new Error("原始数据中未找到吸光度(A)列");
  if (colAA0 === -1) throw new Error("原始数据中未找到A-A₀列");
  if (colCe === -1) throw new Error("原始数据中未找到测得量(μg)列");

  // API: getValue 读取单元格值
  return {
    jiao4: {
      吸光度: sheet.getValue(rowJiao4, colAbs),
      AA0: sheet.getValue(rowJiao4, colAA0),
      测得量: sheet.getValue(rowJiao4, colCe),
    },
    jiao5: {
      吸光度: sheet.getValue(rowJiao5, colAbs),
      AA0: sheet.getValue(rowJiao5, colAA0),
      测得量: sheet.getValue(rowJiao5, colCe),
    },
  };
}

/** 将校准点数据写入"质控结果"Sheet 的"标准曲线核查"区域 */
function writeCalibrationData(
  spread: GC.Spread.Sheets.Workbook,
  jiao4: CalibrationData,
  jiao5: CalibrationData,
): void {
  // API: getSheetFromName 获取质控结果 Sheet
  const sheet = spread.getSheetFromName("质控结果")!;
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 在第 0 列查找"标准曲线核查"锚点行
  const anchorRow = findAnchorRow(sheet, "标准曲线核查");
  if (anchorRow === -1) throw new Error("质控结果中未找到标准曲线核查");

  // 锚点行下一行是表头行
  const headerRow = anchorRow + 1;
  // 扫描表头行匹配各列
  const cols = findColumns(sheet, headerRow, [
    "样品编号",
    "吸光度(A)",
    "减去空白后吸光度(A)",
    "测得量(μg)",
    "相对误差",
    "合格范围",
    "是否合格",
  ]);

  const colSampleId = cols["样品编号"]!;
  const colAbs = cols["吸光度(A)"]!;
  const colAA0 = cols["减去空白后吸光度(A)"]!;
  const colCe = cols["测得量(μg)"]!;
  const colRelErr = cols["相对误差"]!;
  const colRange = cols["合格范围"]!;
  const colQualified = cols["是否合格"]!;

  if (colSampleId === -1) throw new Error("质控结果中未找到样品编号列");
  if (colAbs === -1) throw new Error("质控结果中未找到吸光度(A)列");
  if (colAA0 === -1) throw new Error("质控结果中未找到减去空白后吸光度(A)列");
  if (colCe === -1) throw new Error("质控结果中未找到测得量(μg)列");

  // 公式列：相对误差、是否合格（复制时需调整行号）
  const formulaCols = [colRelErr, colQualified].filter((c) => c !== -1);
  // 静态值列：合格范围（如 "±5" 直接复制）
  const staticValueCols = [colRange].filter((c) => c !== -1);

  // 模板行（已有第一行数据，保持不动）
  const templateRow = headerRow + 1;
  // 校准点4 写入行
  const rowJiao4 = templateRow + 1;
  // 校准点5 写入行
  const rowJiao5 = templateRow + 2;

  // API: suspendPaint 暂停渲染，批量操作时避免闪烁
  spread.suspendPaint();
  try {
    // API: addRows 在校准点4位置插入 2 行
    sheet.addRows(rowJiao4, 2);
    // API: getRowHeight 获取模板行高
    const rowHeight = sheet.getRowHeight(templateRow);

    for (const destRow of [rowJiao4, rowJiao5]) {
      // API: setRowHeight 设置行高
      sheet.setRowHeight(destRow, rowHeight);
      // 逐列复制样式（边框等）
      copyRowStyle(sheet, templateRow, destRow, colCount);
      // 复制公式列（自动调整行号）
      copyRowFormulas(sheet, templateRow, destRow, formulaCols);
      // 复制静态值列
      copyRowStaticValues(sheet, templateRow, destRow, staticValueCols);
    }

    // 写入校准点4 数据 — API: sheet.setValue
    sheet.setValue(rowJiao4, colSampleId, "校准点4");
    sheet.setValue(rowJiao4, colAbs, jiao4.吸光度);
    sheet.setValue(rowJiao4, colAA0, jiao4.AA0);
    sheet.setValue(rowJiao4, colCe, jiao4.测得量);

    // 写入校准点5 数据 — API: sheet.setValue
    sheet.setValue(rowJiao5, colSampleId, "校准点5");
    sheet.setValue(rowJiao5, colAbs, jiao5.吸光度);
    sheet.setValue(rowJiao5, colAA0, jiao5.AA0);
    sheet.setValue(rowJiao5, colCe, jiao5.测得量);
  } finally {
    // API: resumePaint 恢复渲染
    spread.resumePaint();
  }
}

export function standardCurveCheck(spread: GC.Spread.Sheets.Workbook): void {
  // 先读取原始数据
  const { jiao4, jiao5 } = readCalibrationData(spread);
  // 再写入质控结果
  writeCalibrationData(spread, jiao4, jiao5);
}
