import * as GC from "@grapecity-software/spread-sheets";
import {
  getCellText,
  findAnchorRow,
  findColumns,
  copyRowStyle,
  copyRowSpans,
} from "./index";

interface ParallelSampleData {
  // 第一个样品浓度（原样）
  c1: unknown;
  // 第二个样品浓度（P1 样）
  c2: unknown;
  // 平均结果
  avg: unknown;
  // 样品编号
  sampleId: string;
}

/** 从"原始数据"Sheet 读取平行样（含 P1）和原样的样品结果及平均结果 */
function readParallelSampleData(
  spread: GC.Spread.Sheets.Workbook,
): ParallelSampleData {
  // API: getSheetFromName 获取 Sheet
  const sheet = spread.getSheetFromName("原始数据")!;
  // API: getRowCount 获取总行数
  const rowCount = sheet.getRowCount();
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 样品编号所在列号
  let colSampleId = -1;
  // 样品结果所在列号
  let colResult = -1;
  // 平均结果所在列号
  let colAvg = -1;

  for (let r = 0; r < rowCount; r++) {
    for (let c = 0; c < colCount; c++) {
      const v = getCellText(sheet, r, c);
      // 匹配样品编号列
      if (v.includes("样品编号")) colSampleId = c;
      // 匹配样品结果列
      if (v.includes("样品结果")) colResult = c;
      // 匹配平均结果列
      if (v.includes("平均结果")) colAvg = c;
    }
  }

  if (colSampleId === -1) throw new Error("原始数据中未找到样品编号列");
  if (colResult === -1) throw new Error("原始数据中未找到样品结果列");
  if (colAvg === -1) throw new Error("原始数据中未找到平均结果列");

  // P1 样行号、原样行号
  let rowP1 = -1,
    rowOriginal = -1;
  // P1 样样品编号
  let p1Id = "";

  for (let r = 0; r < rowCount; r++) {
    // 读取样品编号
    const id = getCellText(sheet, r, colSampleId);
    // 找含 P1 的样品
    if (id.includes("P1")) {
      rowP1 = r;
      p1Id = id;
      // 去掉 P1 得到原样编号
      const originalId = id.replace("P1", "");
      // 再找原样行
      for (let r2 = 0; r2 < rowCount; r2++) {
        if (getCellText(sheet, r2, colSampleId) === originalId) {
          rowOriginal = r2;
          break;
        }
      }
      break;
    }
  }

  if (rowP1 === -1) throw new Error("原始数据中未找到平行样（含P1）");
  if (rowOriginal === -1) throw new Error("原始数据中未找到原样");

  // API: getValue 读取原样样品结果（第一个样品浓度）
  // API: getValue 读取 P1 样样品结果（第二个样品浓度）
  // API: getValue 读取 P1 样平均结果
  return {
    c1: sheet.getValue(rowOriginal, colResult),
    c2: sheet.getValue(rowP1, colResult),
    avg: sheet.getValue(rowP1, colAvg),
    sampleId: p1Id,
  };
}

/** 将平行样数据写入"质控结果"Sheet 的"平行样检查"区域 */
function writeParallelSampleData(
  spread: GC.Spread.Sheets.Workbook,
  data: ParallelSampleData,
): void {
  // API: getSheetFromName 获取质控结果 Sheet
  const sheet = spread.getSheetFromName("质控结果")!;
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 在第 0 列查找"平行样检查"锚点行
  const anchorRow = findAnchorRow(sheet, "平行样检查");
  if (anchorRow === -1) throw new Error("质控结果中未找到平行样检查");

  // 锚点行下一行是表头行
  const headerRow = anchorRow + 1;

  // 手动扫描表头行，找"样品编号"、两个"样品浓度"列和"平均结果"
  let colSampleId = -1;
  let colConc1 = -1,
    colConc2 = -1;
  let colAvg = -1;

  for (let c = 0; c < colCount; c++) {
    const v = getCellText(sheet, headerRow, c);
    if (v.includes("样品编号")) colSampleId = c;
    // 找到两个"样品浓度"列，分别记录
    if (v.includes("样品浓度")) {
      if (colConc1 === -1) colConc1 = c;
      else if (colConc2 === -1) colConc2 = c;
    }
    if (v.includes("平均")) colAvg = c;
  }

  if (colSampleId === -1) throw new Error("质控结果中未找到样品编号列");
  if (colConc1 === -1) throw new Error("质控结果中未找到第一个样品浓度列");
  if (colConc2 === -1) throw new Error("质控结果中未找到第二个样品浓度列");
  if (colAvg === -1) throw new Error("质控结果中未找到平均结果列");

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
    // 复制合并单元格
    copyRowSpans(sheet, templateRow, destRow);

    // API: setValue 写入样品编号
    sheet.setValue(destRow, colSampleId, data.sampleId);
    // API: setValue 写入第一个样品浓度（原样）
    sheet.setValue(destRow, colConc1, data.c1);
    // API: setValue 写入第二个样品浓度（P1样）
    sheet.setValue(destRow, colConc2, data.c2);
    // API: setValue 写入平均结果
    sheet.setValue(destRow, colAvg, data.avg);
  } finally {
    // API: resumePaint 恢复渲染
    spread.resumePaint();
  }
}

export function parallelSampleCheck(spread: GC.Spread.Sheets.Workbook): void {
  // 先读取原始数据
  const data = readParallelSampleData(spread);
  // 再写入质控结果
  writeParallelSampleData(spread, data);
}
