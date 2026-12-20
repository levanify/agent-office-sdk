import type { Structure, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { whyNotShift } from './holds-positions.ts'
import { pivotReads } from './pivots.ts'
import type { WhyNot } from './writing.ts'

export function whyStructure(policy: Structure | undefined, action: Structure['allowed'][number]): WhyNot<'not_allowed'> | undefined {
  if (policy === undefined || policy.allowed.includes(action)) return undefined
  return { reason: 'not_allowed', message: policy.managed === true ? 'The workbook structure is protected in Excel. Ask its owner to change the protection in Excel' : 'The workbook structure is protected. Change the allowed tab actions with protectWorkbook first' }
}

export type SheetReason = 'deleted' | 'name_taken' | 'bad_name' | 'last_sheet' | 'pivot' | 'unsupported'
export const sheetReasons = ['deleted', 'not_allowed', 'name_taken', 'bad_name', 'last_sheet', 'pivot', 'unsupported'] as const
const bad = (message: string): WhyNot<'bad_name'> => ({ reason: 'bad_name', message })
export function whyNotName(book: WorkbookReader, name: string, own?: SheetReader): WhyNot<'name_taken' | 'bad_name'> | undefined {
  const letter = /[:\\/?*[\]]/.exec(name)
  if (name.trim() === '') return bad('A sheet needs a name')
  if (name.length > 31) return bad(`Excel allows 31 characters in the name of a sheet. "${name}" has ${name.length}`)
  if (letter !== null) return bad(`Excel does not allow ${letter[0]} in the name of a sheet. Leave out : \\ / ? * [ and ]`)
  if (name.startsWith("'") || name.endsWith("'")) return bad("The name of a sheet cannot begin or end with '")
  if (name.toLowerCase() === 'history') return bad('Excel keeps the name History for itself')
  const taken = book.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())
  return taken === undefined || taken.id === own?.id ? undefined : { reason: 'name_taken', message: `There is a sheet called ${taken.name} already. Choose another name` }
}
export function freeName(book: WorkbookReader, name: string): string {
  const base = name.replace(/ \(\d+\)$/, '')
  for (let n = 2; ; n++) { const next = `${base.slice(0, 31 - ` (${n})`.length)} (${n})`; if (book.sheetNamed(next) === undefined) return next }
}
export const whyPivot = (book: WorkbookReader, sheet: SheetReader): WhyNot<'pivot' | 'unsupported'> | undefined =>
  (pivotReads(book, sheet) ? { reason: 'pivot', message: `A pivot table reads the sheet ${sheet.name}, and we cannot change what it reads. Do this in Excel` } : whyNotShift(book))
export const lastSeen = (book: WorkbookReader, sheet: SheetReader): boolean => sheet.visibility === 'visible' && book.sheets.filter((s) => s.visibility === 'visible').length === 1
