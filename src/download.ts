import type { ExportOptions } from './types.js';
import { generateExcel } from './write.js';

export async function downloadExcel<T extends object, Rows extends readonly object[]>(
  options: ExportOptions<T, Rows> & { filename?: string }
): Promise<void> {
  const blob = await generateExcel<T, Rows>(options);
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = options.filename ?? 'excel-export.xlsx';
  document.body.appendChild(link);
  try {
    link.click();
  } finally {
    link.remove();
    // 等浏览器开始处理下载后再释放 URL。
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  }
}
