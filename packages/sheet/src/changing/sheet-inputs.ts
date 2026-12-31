import { isRefusal, refuse, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { SheetId, type SheetId as Id } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Context } from '@office/core'
import { locateSheet } from './where.ts'
import { seedFrom } from './new-keys.ts'

export const Position = Schema.optional(
  Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
    description: 'Where it stands among the sheets, from 1. Leave it out to put it last',
  }),
)
export const newSheetId = (ids: Context['ids']): Id => Schema.decodeUnknownSync(SheetId)(`w_${seedFrom(ids)}`)
export function afterPosition(
  book: WorkbookReader,
  position: number | undefined,
  own?: Id,
): Id | null | Refusal<'invalid'> {
  const others = book.sheets.filter((s) => s.id !== own)
  if (position === undefined) return others.at(-1)?.id ?? null
  if (position > others.length + 1)
    return refuse('invalid', `There are ${book.sheets.length} sheets, so ${position} is no place among them`)
  return others[position - 2]?.id ?? null
}
export function sheetSaid(book: WorkbookReader, name: string): Id | Refusal<'invalid' | 'deleted'> {
  const found = locateSheet(book, name)
  return isRefusal(found) ? found : found.id
}
