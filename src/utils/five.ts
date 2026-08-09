import * as GC from "@grapecity-software/spread-sheets";
import {
  getCellText,
  findAnchorRow,
  findColumns,
  copyRowStyle,
  copyRowSpans,
} from "./index";

/** 从"原始数据"Sheet 读取 QKB 样的样品结果 */
function readBlankSampleData(spread: GC.Spread.Sheets.Workbook): {
  sampleId: string;
  result: unknown;
} {
  // API: getSheetFromName 获取 Sheet
  const sheet = spread.getSheetFromName("原始数据")!;
  // API: getRowCount 获取总行数
  const rowCount = sheet.getRowCount();
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // QKB 样行号
  let rowQKB = -1;
  // 样品结果所在列号
  let colResult = -1;
  // QKB 样品编号
  let qkbId = "";

  for (let r = 0; r < rowCount; r++) {
    for (let c = 0; c < colCount; c++) {
      // 读取单元格文本（去换行）
      const v = getCellText(sheet, r, c);
      // 匹配 QKB 行
      if (v.includes("QKB")) {
        rowQKB = r;
        qkbId = v;
      }
      // 匹配样品结果列
      if (v.includes("样品结果")) colResult = c;
    }
  }

  if (rowQKB === -1) throw new Error("原始数据中未找到 QKB 样");
  if (colResult === -1) throw new Error("原始数据中未找到样品结果列");
  // API: getValue 读取样品结果值
  return { sampleId: qkbId, result: sheet.getValue(rowQKB, colResult) };
}

/** 将全程序空白数据写入"质控结果"Sheet 的"全程序空白检查"区域 */
function writeBlankSampleData(
  spread: GC.Spread.Sheets.Workbook,
  data: { sampleId: string; result: unknown },
): void {
  // API: getSheetFromName 获取质控结果 Sheet
  const sheet = spread.getSheetFromName("质控结果")!;
  // API: getColumnCount 获取总列数
  const colCount = sheet.getColumnCount();

  // 在第 0 列查找"全程序空白检查"锚点行
  const anchorRow = findAnchorRow(sheet, "全程序空白检查");
  if (anchorRow === -1) throw new Error("质控结果中未找到全程序空白检查");

  // 锚点行下一行是表头行
  const headerRow = anchorRow + 1;
  // 扫描表头行匹配各列
  const cols = findColumns(sheet, headerRow, ["样品编号", "样品浓度"]);

  const colSampleId = cols["样品编号"]!;
  const colResult = cols["样品浓度"]!;

  if (colSampleId === -1) throw new Error("质控结果中未找到样品编号列");
  if (colResult === -1) throw new Error("质控结果中未找到样品浓度列");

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
    // API: setValue 写入样品浓度
    sheet.setValue(destRow, colResult, data.result);
  } finally {
    // API: resumePaint 恢复渲染
    spread.resumePaint();
  }
}

export function blankSampleCheck(spread: GC.Spread.Sheets.Workbook): void {
  // 先读取原始数据
  const data = readBlankSampleData(spread);
  // 再写入质控结果
  writeBlankSampleData(spread, data);
}
