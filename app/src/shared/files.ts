/** File helpers shared by the upload UI and tests. */

export const EXCEL_ACCEPT = '.xlsx,.xls';

export function isExcelFileName(name: string): boolean {
  return /\.(xlsx|xls)$/iu.test(name.trim());
}
