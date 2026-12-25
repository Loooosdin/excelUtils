# Excel Utils

基于 ExcelJS 的 TypeScript 工具库，支持读取 XLSX、生成多工作表报表、浏览器下载及 Node.js 保存。2.0 使用命名导出，旧版调用方式见下方迁移表。

## 读取

```ts
import { readExcel, readExcelSheets } from 'excel-utils';

const rows = await readExcel(file, {
  sheet: '员工',
  headerRow: 2,
  headerMap: { 姓名: 'name', 月薪: 'salary' },
});

const all = await readExcelSheets(file, { headerRow: 2 });
```

输入支持 File、Blob、ArrayBuffer、Uint8Array 和 Node.js Buffer。仅解析 XLSX，传统 XLS 请先另存为 XLSX。

- `readExcel` 默认读取标签顺序中的第一张表，返回行数组。`sheet` 可以是从 1 开始的位置或名称。
- `readExcelSheets` 返回以工作表名称为键的对象。所有表使用同一组解析选项。
- `headerRow` 默认 1。表头去除首尾空白，空标题列被忽略，未映射字段保留原名。映射结果为空或重复会抛错。
- `skipEmptyRows` 默认 true。设为 false 保留表头之后至工作表末行之间的空行。缺失值为 null，0 与 false 都是有效值。
- 默认模式保留数字、文本、布尔值和 Date。超链接取文字，富文本合并为文本，公式读取文件内的缓存结果。库不计算公式。缺少缓存或遇到错误单元格时会报告位置。
- `valueMode: 'raw'` 保留数据区的公式、富文本、错误和超链接对象。行记录使用无原型对象，可用 `Object.hasOwn` 检查字段。业务数据类型和必填项由调用方校验。

需要为不同表指定不同的表头时，可以只加载一次文件。

```ts
import { loadWorkbook, parseSheet } from 'excel-utils';

const book = await loadWorkbook(file);
const names = book.worksheets.map((sheet) => sheet.name);
const summary = parseSheet(book.worksheets[0], { headerRow: 3 });
const details = parseSheet(book.worksheets[1]);
```

文件损坏、找不到指定工作表、缺少表头时抛出异常。有合法表头且没有数据时返回空数组。

## 导出

```ts
import { downloadExcel, generateExcel } from 'excel-utils';
import type { SheetOptions } from 'excel-utils';

interface Staff {
  name: string;
  cents: number;
}

const staff: SheetOptions<Staff> = {
  name: '员工',
  data: [{ name: '张三', cents: 125050 }],
  columns: [
    { header: '姓名', key: 'name', width: 18 },
    { header: '月薪', key: 'cents', format: (v) => v / 100, numFmt: '#,##0.00' },
  ],
  freezeHeader: true,
  autoWidth: { min: 10, max: 40 },
  headerStyle: { font: { bold: true } },
};

await downloadExcel({ ...staff, filename: '员工.xlsx' });

const blob = await generateExcel({
  creator: '人事部',
  sheets: [
    staff,
    {
      name: '汇总',
      columns: [{ header: '人数', key: 'count' }],
      data: [{ count: staff.data.length }],
    },
  ],
});
```

| 函数 | 用途 |
| --- | --- |
| `createWorkbook(options)` | 同步创建原生 ExcelJS Workbook，方便继续编辑 |
| `generateExcel(options)` | 返回 Promise<Blob>，用于上传或自定义保存 |
| `downloadExcel(options)` | 触发浏览器下载，文件名默认 excel-export.xlsx |
| `saveExcel(path, options)` | Node.js 独立入口，创建父目录并写入文件，已有同名文件会被覆盖 |

```ts
import { saveExcel } from 'excel-utils/node';

await saveExcel('./reports/员工.xlsx', staff);
```

- `format(value, row, index)` 返回实际写入的单元格值，index 从 0 开始。`numFmt` 控制 Excel 显示格式。列支持 ExcelJS 的 `style`，工作表支持 `worksheetOptions`。
- `autoWidth: true` 按文本长度估算列宽，默认范围为 10 至 50，显式 width 优先。估算不会渲染 Excel 字体或数字格式。
- `freezeHeader` 冻结首行，会覆盖 worksheetOptions.views。未命名的表自动使用 Sheet1、Sheet2 等名称并避开已指定的名称。
- 写入数据及内置样式后依次调用公共 `setupSheet(sheet)` 和当前表的 `setup(sheet)`。所有表完成后调用 `setupWorkbook(book)`。这些回调和 format 都是同步的。
- 至少需要一张表，每张表至少一列。表名冲突、表头为空或重复将导致导出失败。空数据可用于生成只含表头的模板。
- 浏览器端采用内存工作簿。可在使用时通过 `await import('excel-utils')` 延迟加载。Node.js 文件保存同样使用内存工作簿。

## 从旧 API 迁移

| 旧调用 | 2.0 调用 |
| --- | --- |
| 默认导入 ExcelUtils | 按名称导入所需函数 |
| excelToJson(file) | readExcelSheets(file) |
| excelToJson(file, { sheetIdentifier: 1 }) | readExcel(file, { sheet: 1 }) |
| readWorkbook(file) | loadWorkbook(file) |
| readSheet(file, 1) | (await loadWorkbook(file)).worksheets[0] |
| sheetToJson(sheet, headerMap) | parseSheet(sheet, { headerMap }) |
| getExcelInfo(file) | 读取 workbook.worksheets 中的 name |
| sheetName、独立的 workbookConfig 参数 | name、顶层工作簿选项 |
| 多表 setup 在没有局部回调时执行 | setupSheet 在每张表的 setup 前执行 |
| generateExcel 返回 { blob, filename } | 直接返回 Blob，文件名交给下载或保存入口 |
| Node.js 中调用 downloadExcel | 从 excel-utils/node 导入 saveExcel |
| autoFitColumns、freezeFirstRow | autoWidth、freezeHeader |

## 开发

使用 Node.js 22 和 npm，类型声明使用 TypeScript 5.4+ 的 NoInfer。仓库使用 npm 锁文件，ExcelJS 为运行依赖。

- `npm ci` 安装锁定依赖。
- `npm test` 执行运行测试。
- `npm run typecheck` 检查源码、示例和类型用例。
- `npm run build` 输出 ESM、CommonJS 和类型声明至 dist。

更多用法见 [examples](./examples)。项目使用 [MIT 许可](./LICENSE)。
