import type { SheetReader, WorkbookReader } from './workbook.ts'

export const hidesFormula = (book: WorkbookReader, sheet: SheetReader, style: number): boolean =>
  sheet.parts.protection !== null && book.style(style).hidden
