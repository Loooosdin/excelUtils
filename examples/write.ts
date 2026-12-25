import { downloadExcel, generateExcel } from '../src/index.js';
import type { SheetOptions } from '../src/index.js';


interface Employee {
  name: string;
  salaryCents: number;
}

const employees: SheetOptions<Employee> = {
  name: '员工',
  data: [{ name: '张三', salaryCents: 1200000 }],
  columns: [
    { header: '姓名', key: 'name', width: 18 },
    {
      header: '月薪',
      key: 'salaryCents',
      format: (value) => value / 100,
      numFmt: '¥#,##0.00',
    },
  ],
  autoWidth: true,
  freezeHeader: true,
  headerStyle: { font: { bold: true } },
  setup(sheet) {
    sheet.getRow(1).height = 24;
  },
};

export function downloadEmployees() {
  return downloadExcel({ ...employees, filename: '员工信息.xlsx' });
}

export function generateReport() {
  return generateExcel({
    sheets: [
      employees,
      {
        name: '汇总',
        data: [{ count: employees.data.length }],
        columns: [{ header: '人数', key: 'count', format: (count) => count.toFixed(0) }],
      },
    ],
    setupSheet(sheet) {
      sheet.getRow(1).alignment = { horizontal: 'center' };
    },
    setupWorkbook(workbook) {
      workbook.creator = '人事部';
    },
  });
}

export async function saveEmployees(path: string) {
  const { saveExcel } = await import('../src/node.js');
  return saveExcel(path, employees);
}
