import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { loadWorkbook, parseSheet, readExcel, readExcelSheets } from '../src/index.js';

test('删除工作表后仍按标签顺序读取，接受名称与带偏移的 Buffer', async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('删除');
  book.addWorksheet('甲').addRows([['姓名'], ['张三']]);
  book.addWorksheet('乙').addRows([['姓名'], ['李四']]);
  book.removeWorksheet(1);
  const bytes = Buffer.from(await book.xlsx.writeBuffer());
  const source = Buffer.concat([Buffer.from('prefix'), bytes, Buffer.from('suffix')]).subarray(6, -6);
  assert.equal((await readExcel(source))[0].姓名, '张三');
  assert.equal((await readExcel(source, { sheet: '乙' }))[0].姓名, '李四');
  assert.deepEqual(Object.keys(await readExcelSheets(source)), ['甲', '乙']);
  await assert.rejects(readExcel(source, { sheet: 3 }), /未找到工作表/);
});

test('指定表头行，忽略空标题，保留列位置、空行、0 和 false', () => {
  const sheet = new ExcelJS.Workbook().addWorksheet();
  sheet.addRows([['标题'], [' 次数 ', null, '有效'], [0, 10, false], [], [1]]);
  const options = { headerRow: 2, headerMap: { 次数: 'count' } };
  const rows = parseSheet(sheet, options);
  assert.deepEqual({ ...rows[0] }, { count: 0, 有效: false });
  assert.equal(rows[1].有效, null);
  assert.equal(rows.length, 2);
  const all = parseSheet(sheet, { ...options, skipEmptyRows: false });
  assert.deepEqual({ ...all[1] }, { count: null, 有效: null });
});

test('空表头、重复表头和映射冲突都会报错，只有表头可返回空数组', () => {
  const sheet = new ExcelJS.Workbook().addWorksheet('明细');
  assert.throws(() => parseSheet(sheet), /没有有效表头/);
  sheet.addRow(['金额', '金额']);
  assert.throws(() => parseSheet(sheet), /1、2/);
  sheet.getCell('B1').value = '合计';
  assert.throws(() => parseSheet(sheet, { headerMap: { 金额: '合计' } }), /重复映射/);
  assert.deepEqual(parseSheet(sheet), []);
});

test('公式缓存、富文本和超链接支持普通值与原始对象两种模式', async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('结果');
  sheet.addRow(['零', '否', '链接', '内容']);
  sheet.addRow([
    { formula: '1-1', result: 0 },
    { formula: '1=2', result: false },
    { text: '示例', hyperlink: 'https://example.org' },
    { richText: [{ text: '甲' }, { text: '乙' }] },
  ]);
  const bytes = await book.xlsx.writeBuffer();
  const [row] = await readExcel(bytes);
  assert.deepEqual({ ...row }, { 零: 0, 否: false, 链接: '示例', 内容: '甲乙' });
  const [raw] = await readExcel(bytes, { valueMode: 'raw' });
  assert.deepEqual(raw.否, { formula: '1=2', result: false });
  assert.deepEqual(raw.零, { formula: '1-1', result: 0 });
});

test('公式缺缓存和错误单元格保留位置', () => {
  const sheet = new ExcelJS.Workbook().addWorksheet('明细');
  sheet.addRows([['金额'], [{ formula: '1+2' }]]);
  assert.throws(() => parseSheet(sheet), /明细!A2.*缓存/);
  sheet.getCell('A2').value = { error: '#DIV/0!' };
  assert.throws(() => parseSheet(sheet), /明细!A2.*DIV/);
});

test('空文件、损坏文件和旧格式不能被当作空数据', async () => {
  await assert.rejects(loadWorkbook(new Blob()), /为空/);
  await assert.rejects(loadWorkbook(new Uint8Array([1, 2])), /无法解析/);
  await assert.rejects(loadWorkbook(new File(['old'], '旧文件.XLS')), /另存/);
});
