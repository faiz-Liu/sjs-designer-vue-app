import * as GC from "@grapecity-software/spread-sheets";
import {
  getCellText,
  findAnchorRow,
  findColumns,
  copyRowStyle,
  copyRowSpans,
  copyRowFormulas,
  copyRowStaticValues,
} from "./index";

interface SpikedSampleData {
  // 加标样品测定浓度 C₂
  c2: unknown;
  // 原样品测定浓度 C₀
  c0: unknown;
  // 加标样样品编号（含 + 号）
  sampleId: string;
}

/** 从"原始数据"Sheet 读取加标样（含+号）和原样的样品结果 */
function readSpikedSampleData(spread: GC.Spread.Sheets.Workbook): SpikedSampleData {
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

  // 先找列
  for (let r = 0; r < rowCount; r++) {
    for (let c = 0; c < colCount; c++) {
      const v = getCellText(sheet, r, c);
      // 匹配样品编号列
      if (v.includes("样品编号")) colSampleId = c;
      // 匹配样品结果列
      if (v.includes("样品结果")) colResult = c;
    }
  }

  if (colSampleId === -1) throw new Error("原始数据中未找到样品编号列");
  if (colResult === -1) throw new Error("原始数据中未找到样品结果列");

  // 加标样行号、原样行号
  let rowSpiked = -1, rowOriginal = -1;
  // 加标样样品编号
  let spikedId = "";

  for (let r = 0; r < rowCount; r++) {
    // 读取样品编号
    const id = getCellText(sheet, r, colSampleId);
    // 找含 + 号的样品
    if (id.includes("+")) {
      rowSpiked = r;
      spikedId = id;
      // 去掉 + 号得到原样编号
      const originalId = id.replace("+", "");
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

  if (rowSpiked === -1) throw new Error("原始数据中未找到加标样（含+号）");
  if (rowOriginal === -1) throw new Error("原始数据中未找到原样");

  // API: getValue 分别读取加标样和原样的样品结果
  return {
    c2: sheet.getValue(rowSpiked, colResult),
    c0: sheet.getValue(rowOriginal, colResult),
    sampleId: spikedId,
  };
}

/** 将加标样数据写入"质控结果"Sheet 的"加标样检查"区域 */
function writeSpikedSampleData(
  spread: GC.Spread.Sheets.Workbook,
  data: SpikedSampleData,
): void {
  // API: getSheetFromName 获取质控结果 Sheet
  const sheet = spread.getSheetFromName("质控结果")!;
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 在第 0 列查找"加标样检查"锚点行
  const anchorRow = findAnchorRow(sheet, "加标样检查");
  if (anchorRow === -1) throw new Error("质控结果中未找到加标样检查");

  // 锚点行下一行是表头行
  const headerRow = anchorRow + 1;
  // 扫描表头行匹配各列
  const cols = findColumns(sheet, headerRow, [
    "样品编号", "加标样品测定浓度C₂", "原样品测定浓度C₀",
    "加标回收率P", "合格范围", "是否合格",
  ]);

  const colSampleId = cols["样品编号"]!;
  const colC2 = cols["加标样品测定浓度C₂"]!;
  const colC0 = cols["原样品测定浓度C₀"]!;

  if (colSampleId === -1) throw new Error("质控结果中未找到样品编号列");
  if (colC2 === -1) throw new Error("质控结果中未找到加标样品测定浓度C₂列");
  if (colC0 === -1) throw new Error("质控结果中未找到原样品测定浓度C₀列");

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
    // API: setValue 写入加标样品测定浓度 C₂
    sheet.setValue(destRow, colC2, data.c2);
    // API: setValue 写入原样品测定浓度 C₀
    sheet.setValue(destRow, colC0, data.c0);
  } finally {
    // API: resumePaint 恢复渲染
    spread.resumePaint();
  }
}

export function spikedSampleCheck(spread: GC.Spread.Sheets.Workbook): void {
  // 先读取原始数据
  const data = readSpikedSampleData(spread);
  // 再写入质控结果
  writeSpikedSampleData(spread, data);
}
