import { loadWorkbook, parseSheet, readExcel, readExcelSheets } from '../src/index.js';
import type { ExcelSource } from '../src/index.js';

export function readEmployees(source: ExcelSource) {
  return readExcel(source, {
    sheet: '员工',
    headerMap: { 姓名: 'name', 月薪: 'salary' },
  });
}

export function readAll(source: ExcelSource) {
  return readExcelSheets(source, { valueMode: 'raw' });
}

export async function readDifferentHeaders(source: ExcelSource) {
  const workbook = await loadWorkbook(source);
  return workbook.worksheets.map((sheet) => ({
    name: sheet.name,
    rows: parseSheet(sheet, { headerRow: sheet.name === '汇总' ? 3 : 1 }),
  }));
}
