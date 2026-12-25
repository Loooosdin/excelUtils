import ExcelJS from 'exceljs';
import type { Workbook } from 'exceljs';
import type { ExcelSource } from './types.js';

export async function loadWorkbook(source: ExcelSource): Promise<Workbook> {
  if (typeof File !== 'undefined' && source instanceof File && /\.xls$/i.test(source.name)) {
    throw new Error('不支持 .xls 文件，请先另存为 .xlsx');
  }

  // Buffer 和 subarray 可能只引用底层缓冲区中的一段数据。
  const buffer = source instanceof Uint8Array
    ? new Uint8Array(source).buffer
    : source instanceof ArrayBuffer ? source : await source.arrayBuffer();

  if (!buffer.byteLength) throw new Error('Excel 文件为空');
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch (cause) {
    throw new Error('无法解析 XLSX 文件，请检查格式及文件是否损坏', { cause });
  }
  return workbook;
}

export function selectSheet(workbook: Workbook, sheet: number | string) {
  // ExcelJS 的 getWorksheet(number) 按内部 ID 查找，删除或移动工作表后 ID 与顺序可能不同。
  const worksheet = typeof sheet === 'number'
    ? workbook.worksheets[sheet - 1]
    : workbook.getWorksheet(sheet);
  if (!worksheet) throw new Error(`未找到工作表「${sheet}」`);
  return worksheet;
}
