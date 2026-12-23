import { refuse, type Place, type Refusal } from '@office/core'
import { whyCellSelection } from '../model/selection-policy.ts'
import { readSpot, quotedSheet, writeBox } from '../model/address.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import { placeOfArea, readAreaName } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'

function at(book: WorkbookReader, address: string): Place | Refusal | undefined {
  const parsed = readSpot(address)
  if (parsed?.sheet === undefined || parsed.whole !== 'cells' || parsed.box === undefined) return undefined
  const sheet = book.sheetNamed(parsed.sheet)
  if (sheet?.visibility !== 'visible') return undefined
  const why = whyCellSelection(book, sheet, parsed.box)
  if (why !== undefined) return refuse('not_allowed', why)
  const area = areaIn(sheet, parsed.box)
  return area === undefined ? undefined : placeOfArea(sheet.id, area)
}
function address(book: WorkbookReader, place: string): string | undefined {
  const named = readAreaName(place)
  if (named?.rows === undefined || named.columns === undefined) return undefined
  const sheet = book.sheets.find((s) => s.id === named.sheet)
  if (sheet?.visibility !== 'visible') return undefined
  const box = boxIn(sheet, {
    fromRow: named.rows.from,
    toRow: named.rows.to,
    fromColumn: named.columns.from,
    toColumn: named.columns.to,
  })
  return box === undefined || whyCellSelection(book, sheet, box) !== undefined
    ? undefined
    : quotedSheet(sheet.name) + '!' + writeBox(box)
}
export const spreadsheetSelections = { at, address } as const
