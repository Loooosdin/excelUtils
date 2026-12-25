import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { createWorkbook, generateExcel, loadWorkbook, readExcel } from '../src/index.js';
import { saveExcel } from '../src/node.js';

const base = { data: [{ n: 0 }], columns: [{ key: 'n', header: '数值' }] } as const;

test('多表自动名称避让显式名称，回调按公共、局部、工作簿顺序执行', () => {
  const events: string[] = [];
  const book = createWorkbook({
    sheets: [
      { ...base, setup: (sheet) => events.push('local ' + sheet.name) },
      { ...base, name: 'Sheet1' },
      base,
    ],
    setupSheet: (sheet) => events.push(sheet.name),
    setupWorkbook: (workbook) => events.push('total ' + workbook.worksheets.length),
  });
  assert.deepEqual(book.worksheets.map((sheet) => sheet.name), ['Sheet2', 'Sheet1', 'Sheet3']);
  assert.deepEqual(events, ['Sheet2', 'local Sheet2', 'Sheet1', 'Sheet3', 'total 3']);
});

test('配置错误时整份报表失败，不执行前面工作表的回调', () => {
  assert.throws(() => createWorkbook({ sheets: [] }), /至少/);
  assert.throws(() => createWorkbook({
    sheets: [{ ...base, setup: () => assert.fail() }, { ...base, name: '明细', columns: [] }],
  }), /明细.*导出列/);
  assert.throws(() => createWorkbook({
    sheets: [{ ...base, name: 'Data' }, { ...base, name: 'data' }],
  }), /名称重复/);
  assert.throws(() => createWorkbook({ ...base, columns: [...base.columns, ...base.columns] }), /表头/);
});

test('XLSX 往返保留转换后的数值、日期、样式、列宽和冻结状态', async () => {
  const date = new Date('2025-01-01T00:00:00Z');
  const blob = await generateExcel({
    data: [{ cents: 1250, date, title: '很长的中文标题' }],
    columns: [
      { key: 'cents', header: '金额', format: (v) => v / 100, numFmt: '0.00', width: 8 },
      { key: 'date', header: '日期', numFmt: 'yyyy-mm-dd' },
      { key: 'title', header: '标题' },
    ],
    autoWidth: { min: 5, max: 14 },
    freezeHeader: true,
    headerStyle: { font: { bold: true } },
  });
  const [row] = await readExcel(blob);
  assert.equal(row.金额, 12.5);
  assert.deepEqual(row.日期, date);
  const [sheet] = (await loadWorkbook(blob)).worksheets;
  assert.equal(sheet.getCell('A2').numFmt, '0.00');
  assert.equal(sheet.getCell('A1').font.bold, true);
  assert.equal(sheet.getColumn(1).width, 8);
  assert.equal(sheet.getColumn(3).width, 14);
  assert.equal(sheet.views[0].state, 'frozen');
});

test('Node 入口自动创建目录并保存可重新读取的文件', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'excel-utils-'));
  t.after(() => rm(dir, { recursive: true }));
  const filename = join(dir, 'report', 'data.xlsx');
  await saveExcel(filename, base);
  assert.equal((await readExcel(await readFile(filename)))[0].数值, 0);
});
