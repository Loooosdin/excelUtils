import { mkdir } from 'node:fs/promises';
import { dirname } from 'node:path';
import type { ExportOptions } from './types.js';
import { createWorkbook } from './write.js';

export async function saveExcel<T extends object, Rows extends readonly object[]>(
  filename: string,
  options: ExportOptions<T, Rows>
): Promise<void> {
  const workbook = createWorkbook<T, Rows>(options);
  await mkdir(dirname(filename), { recursive: true });
  await workbook.xlsx.writeFile(filename);
}
