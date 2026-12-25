import ExcelJS from 'exceljs';
import type { Workbook } from 'exceljs';
import type { ExportOptions, SheetOptions } from './types.js';

export function createWorkbook<T extends object, Rows extends readonly object[]>(
  options: ExportOptions<T, Rows>
): Workbook {
  // 异构表在此处统一迭代。每列只用自己的 key 取同一张表的值，字段类型在公开入口约束。
  const sheets = ('sheets' in options ? options.sheets : [options]) as
    readonly SheetOptions<Record<string, unknown>>[];
  if (!sheets.length) throw new Error('至少需要一张工作表');

  const names = new Set<string>();
  for (const { name } of sheets) {
    if (name === undefined) continue;
    if (!name.trim() || name.length > 31) throw new Error(`工作表名称长度应为 1 至 31 个字符「${name}」`);
    if (names.has(name.toLowerCase())) throw new Error(`工作表名称重复「${name}」`);
    names.add(name.toLowerCase());
  }

  let next = 1;
  const plans = sheets.map((sheet) => {
    let name = sheet.name;
    if (name === undefined) {
      // 显式名称优先，自动命名跳过所有已预留的名称。
      while (names.has(`sheet${next}`)) next++;
      name = `Sheet${next++}`;
    }
    if (!sheet.columns.length) throw new Error(`工作表「${name}」未配置导出列`);
    const headers = new Set<string>();
    for (const column of sheet.columns) {
      const header = column.header.trim();
      if (!header || headers.has(header)) throw new Error(`工作表「${name}」表头为空或重复「${header}」`);
      headers.add(header);
    }
    return { sheet, name };
  });

  const workbook = new ExcelJS.Workbook();
  workbook.creator = options.creator ?? 'Excel Utils';
  workbook.lastModifiedBy = options.lastModifiedBy ?? workbook.creator;
  if (options.created) workbook.created = options.created;
  if (options.modified) workbook.modified = options.modified;
  if (options.lastPrinted) workbook.lastPrinted = options.lastPrinted;

  for (const { sheet, name } of plans) {
    const { columns, autoWidth, headerStyle } = sheet;
    const worksheet = workbook.addWorksheet(name, sheet.worksheetOptions);
    if (sheet.freezeHeader) worksheet.views = [{ state: 'frozen', ySplit: 1 }];

    worksheet.columns = columns.map(({ header, key, width, style, numFmt }) => ({
      header,
      key,
      width,
      style: numFmt === undefined ? { ...style } : { ...style, numFmt },
    }));
    if (headerStyle) {
      worksheet.getRow(1).eachCell((cell) => {
        cell.style = { ...cell.style, ...headerStyle };
      });
    }

    sheet.data.forEach((row, index) => {
      // 按列顺序写入，允许同一字段通过不同 format 生成多个展示列。
      worksheet.addRow(columns.map(({ key, format }) =>
        format ? format(row[key], row, index) : row[key]
      ));
    });

    if (autoWidth) {
      const { min = 10, max = 50 } = autoWidth === true ? {} : autoWidth;
      worksheet.columns.forEach((column, i) => {
        if (columns[i].width !== undefined) return;
        let width = min;
        worksheet.getColumn(i + 1).eachCell((cell) => {
          // 使用写入后的文本估算宽度，宽字符按两格计算，多行内容取最长一行。
          const text = cell.value instanceof Date ? cell.value.toISOString().slice(0, 10) : cell.text;
          for (const line of text.split(/\r?\n/)) {
            let length = 0;
            for (const char of line) length += char.charCodeAt(0) > 255 ? 2 : 1;
            width = Math.max(width, length + 2);
          }
        });
        column.width = Math.min(width, max);
      });
    }
    options.setupSheet?.(worksheet);
    sheet.setup?.(worksheet);
  }

  options.setupWorkbook?.(workbook);
  return workbook;
}

export async function generateExcel<T extends object, Rows extends readonly object[]>(
  options: ExportOptions<T, Rows>
): Promise<Blob> {
  const buffer = await createWorkbook<T, Rows>(options).xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
