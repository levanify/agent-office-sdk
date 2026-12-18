import { UserText } from '@office/core'
import { SourceId, type Source } from '@office/draw'
import type { Box } from './address.ts'
import { areaIn, boxIn, cellsIn, crosses, joined, minus } from './boxes.ts'
import { areaName, readAreaName } from './place.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'

export function boxAt(sheet: SheetReader, at: string, reach: { readonly rows: number; readonly columns: number } = { rows: sheet.rows.length, columns: sheet.columns.length }): Box | undefined {
  const named = readAreaName(at)
  if (named?.sheet !== sheet.id) return undefined
  const fromRow = named.rows?.from ?? sheet.rows.keyAt(1), toRow = named.rows?.to ?? sheet.rows.keyAt(Math.max(1, reach.rows)), fromColumn = named.columns?.from ?? sheet.columns.keyAt(1), toColumn = named.columns?.to ?? sheet.columns.keyAt(Math.max(1, reach.columns))
  return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined ? undefined : boxIn(sheet, { fromRow, toRow, fromColumn, toColumn })
}
export function citedCells(book: WorkbookReader, anchor: UserText): UserText {
  const named = readAreaName(anchor), sheet = named === undefined || named.whole === 'cells' ? undefined : book.sheets.find((s) => s.id === named.sheet), box = sheet === undefined ? undefined : boxAt(sheet, anchor, sheet.used), area = sheet === undefined || box === undefined ? undefined : areaIn(sheet, box)
  return sheet === undefined || area === undefined ? anchor : UserText.parse(areaName(sheet.id, area))
}
export function cutInto(sheet: SheetReader, source: Source, pieces: (box: Box) => readonly Box[]): readonly Source[] {
  const box = boxAt(sheet, source.at), parts = box === undefined ? [] : pieces(box), [first] = parts
  if (box === undefined || parts.length === 1 && first !== undefined && cellsIn(first) === cellsIn(box)) return [source]
  return parts.flatMap((part, i) => {
    const area = areaIn(sheet, part)
    return area === undefined ? [] : [{ ...source, id: i === 0 ? source.id : SourceId.parse(`${source.id}x${area.fromRow}x${area.fromColumn}`), at: UserText.parse(areaName(sheet.id, area)) }]
  })
}
export function piecesWithout(holes: readonly Box[]): (box: Box) => readonly Box[] {
  return (box) => { const hit = holes.filter((hole) => crosses(hole, box)); return hit.length === 0 ? [box] : joined(hit.reduce<readonly Box[]>((left, hole) => left.flatMap((piece) => minus(piece, hole)), [box])) }
}
export function sourceWithout(book: WorkbookReader, source: Source, gone: UserText): readonly Source[] {
  const sheet = book.sheets.find((s) => s.id === readAreaName(gone)?.sheet), hole = sheet === undefined ? undefined : boxAt(sheet, gone)
  return sheet === undefined || hole === undefined ? [source] : cutInto(sheet, source, piecesWithout([hole]))
}
