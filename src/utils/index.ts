import * as GC from "@grapecity-software/spread-sheets";

/** 获取单元格文本（去除换行符，统一为字符串）— API: sheet.getValue() */
export function getCellText(
  sheet: GC.Spread.Sheets.Worksheet,
  r: number,
  c: number,
): string {
  // getValue 获取单元格原始值，?? "" 处理 null，replace 去除换行符
  return String(sheet.getValue(r, c) ?? "").replace(/\n/g, "");
}

/** 在指定 Sheet 的第 0 列查找包含关键词的行号 — API: sheet.getRowCount(), sheet.getValue() */
export function findAnchorRow(
  sheet: GC.Spread.Sheets.Worksheet,
  keyword: string,
): number {
  // 获取总行数
  const rowCount = sheet.getRowCount();
  for (let r = 0; r < rowCount; r++) {
    // 遍历第 0 列找关键词f
    if (getCellText(sheet, r, 0).includes(keyword)) return r;
  }
  // 未找到返回 -1
  return -1;
}

/** 扫描表头行，返回各关键词对应的列索引 — API: sheet.getColumnCount(), sheet.getValue() */
export function findColumns(
  sheet: GC.Spread.Sheets.Worksheet,
  headerRow: number,
  keywords: string[],
): Record<string, number> {
  // 获取总列数
  const colCount = sheet.getColumnCount();
  const result: Record<string, number> = {};
  // 初始化所有关键词为 -1
  for (const kw of keywords) result[kw] = -1;
  for (let c = 0; c < colCount; c++) {
    // 读取表头行每个单元格文本c
    const v = getCellText(sheet, headerRow, c);
    for (const kw of keywords) {
      // 只记录第一次匹配，避免后面的列覆盖
      if (result[kw] === -1 && v.includes(kw)) result[kw] = c;
    }
  }
  return result;
}

/** 将公式中的模板行号替换为目标行号（SpreadJS 公式用 1-based 行号）— 纯字符串处理 */
export function shiftFormulaRow(
  formula: string,
  templateRow: number,
  destRow: number,
): string {
  // 0-based 转 1-based
  const oldRow = templateRow + 1;
  const newRow = destRow + 1;
  // 正则只匹配单元格引用（如 H4、$H$4），不碰公式中的其他数字
  return formula.replace(
    new RegExp(`(\\$?[A-Z]+\\$?)${oldRow}(?![0-9])`, "g"),
    `$1${newRow}`,
  );
}

/** 将 0-based 列索引转为 Excel 列字母（0→A, 25→Z, 26→AA）— 纯数学转换 */
export function colIndexToLetter(col: number): string {
  let letter = "";
  let n = col;
  while (n >= 0) {
    // 取余转字母
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

/** 逐列复制样式（边框等）从模板行到目标行 — API: sheet.getActualStyle(), sheet.setStyle() */
export function copyRowStyle(
  sheet: GC.Spread.Sheets.Worksheet,
  templateRow: number,
  destRow: number,
  colCount: number,
): void {
  for (let c = 0; c < colCount; c++) {
    // getActualStyle 获取单元格的实际样式（含继承）
    const style = sheet.getActualStyle(templateRow, c);
    // setStyle 设置到目标单元格
    if (style) sheet.setStyle(destRow, c, style);
  }
}

/** 复制合并单元格从模板行到目标行 — API: sheet.getSpans(), sheet.addSpan() */
export function copyRowSpans(
  sheet: GC.Spread.Sheets.Worksheet,
  templateRow: number,
  destRow: number,
): void {
  // 获取 Sheet 中所有合并单元格信息
  const spans = sheet.getSpans();
  for (const span of spans) {
    if (span.row === templateRow) {
      // addSpan 在目标行创建相同列跨度的合并
      sheet.addSpan(destRow, span.col, 1, span.colCount);
    }
  }
}

/** 复制公式列（getFormula → 替换行号 → setFormula）— API: sheet.getFormula(), sheet.setFormula() */
export function copyRowFormulas(
  sheet: GC.Spread.Sheets.Worksheet,
  templateRow: number,
  destRow: number,
  formulaCols: number[],
): void {
  for (const col of formulaCols) {
    // getFormula 获取公式字符串（如 "=IF(H4=...)"），无公式则返回 null
    const formula = sheet.getFormula(templateRow, col);
    if (formula) {
      // shiftFormulaRow 替换行号后 setFormula 写入目标单元格
      sheet.setFormula(destRow, col, shiftFormulaRow(formula, templateRow, destRow));
    }
  }
}

/** 复制静态值列（getValue → setValue）— API: sheet.getValue(), sheet.setValue() */
export function copyRowStaticValues(
  sheet: GC.Spread.Sheets.Worksheet,
  templateRow: number,
  destRow: number,
  staticValueCols: number[],
): void {
  for (const col of staticValueCols) {
    // getValue 读取模板行单元格值，setValue 写入目标行
    sheet.setValue(destRow, col, sheet.getValue(templateRow, col));
  }
}
