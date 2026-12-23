import type { WorkbookReader } from '../model/workbook.ts'
import type { SheetId } from '../model/ids.ts'
export { whyBadName } from '../model/defined-name.ts'
export const tableNames = (book: WorkbookReader): readonly string[] =>
  book.sheets.flatMap((s) => s.parts.tables.map((t) => t.name.toString()))
export const allNames = (book: WorkbookReader): readonly string[] => [
  ...tableNames(book),
  ...book.names.map((n) => n.name.toString()),
]
export const findName = (
  book: WorkbookReader,
  name: string,
  sheet: SheetId | undefined,
): WorkbookReader['names'][number] | undefined =>
  book.names.find((n) => n.name.toLowerCase() === name.toLowerCase() && n.sheet === sheet)
