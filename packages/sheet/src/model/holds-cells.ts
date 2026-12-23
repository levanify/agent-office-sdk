import type { SheetReader, WorkbookReader } from './workbook.ts'

export const noCellsText = (sheet: SheetReader): string =>
  `${sheet.name} is a sheet of charts, macros or dialogs, and has no cells that we can change. Use another sheet, or change this one in Excel`
export const holdsCells = (book: WorkbookReader, sheet: SheetReader): boolean =>
  sheet.parts.chartTab !== true && (sheet.part === undefined || book.keptPart(sheet.part) === undefined)
