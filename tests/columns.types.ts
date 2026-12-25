import { createWorkbook, readExcel } from '../src/index.js';
import type { ExcelSource, ExcelValue } from '../src/index.js';

// 只供静态检查使用。字段拼写错误和跨列误用都应在调用处被发现。
export async function checkTypes(source: ExcelSource) {
  const data = [{ amount: 1, name: 'A' }];
  createWorkbook({
    data,
    columns: [
      { key: 'amount', header: '金额', format: (value) => value.toFixed(2) },
      { key: 'name', header: '名称', format: (value) => value.toUpperCase() },
      // @ts-expect-error 数据没有 amout 字段
      { key: 'amout', header: '无效' },
    ],
  });
  createWorkbook({
    sheets: [
      { data, columns: [{ key: 'name', header: '名称' }] },
      {
        data: [{ count: 1 }],
        columns: [
          // @ts-expect-error 第二张表不存在 name
          { key: 'name', header: '名称' },
        ],
      },
    ],
  });

  const [row] = await readExcel(source, { sheet: 1 });
  const value: ExcelValue = row.amount;
  const [raw] = await readExcel(source, { valueMode: 'raw' });
  // @ts-expect-error 原始值可能是公式等对象
  const invalid: ExcelValue = raw.amount;
  return [value, invalid];
}
