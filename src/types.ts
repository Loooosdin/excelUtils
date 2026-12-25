import type { AddWorksheetOptions, CellValue, Style, Workbook, Worksheet } from 'exceljs';

export type ExcelSource = Blob | ArrayBuffer | Uint8Array;
export type ExcelValue = string | number | boolean | Date | null;
export type RowData<V = ExcelValue> = Record<string, V>;

export interface ParseOptions {
  /** Excel 中的实际行号，从 1 开始。 */
  headerRow?: number;
  headerMap?: Readonly<Record<string, string>>;
  skipEmptyRows?: boolean;
  valueMode?: 'value' | 'raw';
}

export interface ReadOptions extends ParseOptions {
  /** 数字按标签顺序从 1 开始，字符串按工作表名称匹配。 */
  sheet?: number | string;
}

export type ParsedRow<O extends ParseOptions> =
  RowData<'valueMode' extends keyof O ? 'raw' extends O['valueMode'] ? CellValue : ExcelValue : ExcelValue>;

// 按字段分别构造列类型，确保 format 的 value 与 key 对应。
export type ExcelColumn<T extends object> = {
  [K in keyof T & string]-?: {
    key: K;
    header: string;
    width?: number;
    numFmt?: string;
    style?: Partial<Style>;
    format?: (value: T[K], row: T, index: number) => CellValue;
  }
}[keyof T & string];

export interface SheetOptions<T extends object> {
  name?: string;
  data: readonly T[];
  columns: readonly ExcelColumn<NoInfer<T>>[];
  worksheetOptions?: Partial<AddWorksheetOptions>;
  headerStyle?: Partial<Style>;
  autoWidth?: boolean | { min?: number; max?: number };
  freezeHeader?: boolean;
  setup?: (sheet: Worksheet) => void;
}

interface WorkbookOptions {
  creator?: string;
  lastModifiedBy?: string;
  created?: Date;
  modified?: Date;
  lastPrinted?: Date;
  setupSheet?: (sheet: Worksheet) => void;
  setupWorkbook?: (workbook: Workbook) => void;
}

/** 每张表从自己的 data 推导行类型，允许同一工作簿包含不同结构的数据。 */
export type ExportOptions<T extends object, Rows extends readonly object[] = readonly object[]> =
  WorkbookOptions & (SheetOptions<T> | {
    sheets: { [I in keyof Rows]: SheetOptions<Rows[I]> };
  });
