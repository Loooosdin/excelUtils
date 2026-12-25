import type { Cell, CellValue, Row, Worksheet } from 'exceljs';
import type { ExcelSource, ParsedRow, ParseOptions, ReadOptions, RowData } from './types.js';
import { loadWorkbook, selectSheet } from './workbook.js';

function readCell(cell: Cell | undefined, raw: boolean): CellValue {
  if (!cell) return null;
  const value = cell.value;
  if (value == null || typeof value !== 'object' || value instanceof Date) return value ?? null;

  const location = () => `${cell.worksheet.name}!${cell.address}`;
  if ('formula' in value || 'sharedFormula' in value) {
    // ExcelJS 4.4 的 value 拷贝会遗漏 0 和 false，直接从单元格读取缓存结果。
    const result: CellValue = cell.result;
    if (raw) return result === undefined ? value : { ...value, result };
    if (result == null) throw new Error(`${location()} 的公式没有缓存结果`);
    if (typeof result === 'object' && 'error' in result) {
      throw new Error(`${location()} 公式错误 ${result.error}`);
    }
    return result;
  }
  if (raw) return value;
  if ('error' in value) throw new Error(`${location()} 单元格错误 ${value.error}`);
  if ('richText' in value) return value.richText.map((part) => part.text).join('');
  return value.text;
}

export function parseSheet<O extends ParseOptions = {}>(sheet: Worksheet, options?: O): ParsedRow<O>[];
export function parseSheet(sheet: Worksheet, options: ParseOptions = {}): RowData<CellValue>[] {
  const { headerRow = 1, headerMap = {}, skipEmptyRows = true, valueMode = 'value' } = options;
  if (!Number.isInteger(headerRow) || headerRow < 1) throw new Error('headerRow 必须是正整数');

  // 保留实际列号，空表头列不会导致其右侧的数据错位。
  const columns = new Map<string, number>();
  sheet.findRow(headerRow)?.eachCell((cell, number) => {
    const header = String(readCell(cell, false) ?? '').trim();
    if (!header) return;
    const key = Object.hasOwn(headerMap, header) ? headerMap[header].trim() : header;
    if (!key) throw new Error(`${sheet.name}!${cell.address} 的映射字段为空`);
    const previous = columns.get(key);
    if (previous) {
      throw new Error(`工作表「${sheet.name}」第 ${previous}、${number} 列重复映射到「${key}」`);
    }
    columns.set(key, number);
  });
  if (!columns.size) throw new Error(`工作表「${sheet.name}」第 ${headerRow} 行没有有效表头`);

  const rows: RowData<CellValue>[] = [];
  function append(row?: Row) {
    const record: RowData<CellValue> = Object.create(null);
    let populated = false;
    for (const [key, number] of columns) {
      const value = readCell(row?.findCell(number), valueMode === 'raw');
      record[key] = value;
      if (value != null && value !== '') populated = true;
    }
    if (populated || !skipEmptyRows) rows.push(record);
  }

  if (skipEmptyRows) {
    sheet.eachRow((row, number) => {
      if (number > headerRow) append(row);
    });
  } else {
    // findRow 不会为缺失的行创建 ExcelJS 对象。
    for (let i = headerRow + 1; i <= sheet.rowCount; i++) append(sheet.findRow(i));
  }
  return rows;
}

export async function readExcel<O extends ReadOptions = {}>(
  source: ExcelSource,
  options?: O
): Promise<ParsedRow<O>[]> {
  const workbook = await loadWorkbook(source);
  return parseSheet<O>(selectSheet(workbook, options?.sheet ?? 1), options);
}

export async function readExcelSheets<O extends ParseOptions = {}>(
  source: ExcelSource,
  options?: O
): Promise<Record<string, ParsedRow<O>[]>> {
  const workbook = await loadWorkbook(source);
  return Object.fromEntries(
    workbook.worksheets.map((sheet) => [sheet.name, parseSheet<O>(sheet, options)])
  );
}
