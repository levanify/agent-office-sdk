import type { WorkbookReader } from '../model/workbook.ts'
import type { SheetId } from '../model/ids.ts'
import { mostColumns } from '../model/ids.ts'
import { columnPosition } from '../model/address.ts'
import type { WhyNot } from './writing.ts'

const shape = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u, cell = /^([A-Za-z]{1,3})(\d+)$/, corner = /^(R\d*(C\d*)?|C\d*)$/i
export function whyBadName(name: string): WhyNot<'bad_name'> | undefined {
  const at = cell.exec(name), bad = (message: string): WhyNot<'bad_name'> => ({ reason: 'bad_name', message })
  if (name.length > 255) return bad('Excel allows 255 characters in a name')
  if (!shape.test(name)) return bad(`Excel does not allow the name "${name}". A name begins with a letter or _, and holds only letters, numbers, _ and .`)
  if (corner.test(name) || at !== null && columnPosition((at[1] ?? '').toUpperCase()) <= mostColumns && Number(at[2]) <= 1_048_576) return bad(`"${name}" looks like the address of a cell. Choose another name`)
  return /^(true|false)$/i.test(name) ? bad(`"${name}" is a value. Choose another name`) : undefined
}
export const tableNames = (book: WorkbookReader): readonly string[] => book.sheets.flatMap((s) => s.parts.tables.map((t) => t.name.toString()))
export const allNames = (book: WorkbookReader): readonly string[] => [...tableNames(book), ...book.names.map((n) => n.name.toString())]
export const findName = (book: WorkbookReader, name: string, sheet: SheetId | undefined): WorkbookReader['names'][number] | undefined => book.names.find((n) => n.name.toLowerCase() === name.toLowerCase() && n.sheet === sheet)
