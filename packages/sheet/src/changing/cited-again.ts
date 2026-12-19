import { isRefusal, type RawEdit } from '@office/core'
import { citedLater } from '@office/draw'
import { crosses } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Here } from './edit-parts.ts'
import type { MayGo } from './links-may-go.ts'
import { locate } from './where.ts'
import { whyLinked, type Spot } from './writing.ts'

export function mayGo(book: WorkbookReader, asked: boolean | undefined, writes: readonly Here[], later: readonly RawEdit[] | undefined): { readonly linksMayGo?: MayGo } {
  if (asked === true) return { linksMayGo: true }
  if (writes.every(({ sheet, box }) => whyLinked(book, sheet, [box]) === undefined)) return {}
  const areas = citedLater(later).flatMap((at) => { const found = locate(book, at); return !isRefusal(found) && writes.some((w) => w.sheet.id === found.sheet.id && crosses(w.box, found.box)) ? [{ sheet: found.sheet.id, area: found.area }] : [] })
  return areas.length === 0 ? {} : { linksMayGo: areas }
}
export function writtenOn(sheet: SheetReader, spots: readonly Spot[]): readonly Here[] {
  let box = { fromRow: Number.POSITIVE_INFINITY, fromColumn: Number.POSITIVE_INFINITY, toRow: 0, toColumn: 0 }
  for (const spot of spots) {
    const row = sheet.rows.positionOf(spot.row), column = sheet.columns.positionOf(spot.column)
    if (row !== undefined && column !== undefined) box = { fromRow: Math.min(box.fromRow, row), fromColumn: Math.min(box.fromColumn, column), toRow: Math.max(box.toRow, row), toColumn: Math.max(box.toColumn, column) }
  }
  return box.toRow === 0 ? [] : [{ sheet, box }]
}
