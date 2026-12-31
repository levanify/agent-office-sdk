import { Schema } from 'effect'
import { UserText } from '@office/core'
import { readSpot, writeBox, quotedSheet, type Box, type Spot } from './address.ts'
import { areaIn, boxIn } from './boxes.ts'
import type { Area } from './cell.ts'
import { addressOfDrawing } from './drawing-place.ts'
import type { RowKey, ColumnKey, SheetId } from './ids.ts'
import { areaName, readAreaName } from './place.ts'
import type { Seen, WorkbookReader, SheetReader } from './workbook.ts'
export interface Found {
  readonly sheet: SheetReader
  readonly box: Box
  readonly area: Area
  readonly whole: Spot['whole']
}

export const find = (book: WorkbookReader, address: string): Found | undefined => {
  const spot = readSpot(address),
    sheet = spot?.sheet === undefined ? book.sheets[0] : book.sheetNamed(spot.sheet)
  if (spot === undefined || sheet === undefined) return undefined
  const box = spot.box ?? {
    fromRow: 1,
    fromColumn: 1,
    toRow: Math.max(1, sheet.used.rows),
    toColumn: Math.max(1, sheet.used.columns),
  }
  const area = areaIn(sheet, box)
  return area === undefined ? undefined : { sheet, box, area, whole: spot.whole }
}
export const anchorFor = (book: WorkbookReader, address: string): UserText | undefined => {
  const seen = book.seen,
    { text, rows: madeRow, columns: madeColumn } = withoutMadeNames(address, seen, (sheet) => book.sheet(sheet)?.name),
    spot = readSpot(text),
    name = spot?.sheet?.toLowerCase()
  const before = seen?.sheets.find((s) => s.name.toLowerCase() === name),
    sheet =
      name === undefined
        ? book.sheets[0]
        : (book.sheetNamed(name) ?? (before === undefined ? undefined : book.sheet(before.id)))
  if (sheet === undefined || spot === undefined) return undefined
  const rows = seen?.rows(sheet.id) ?? sheet.rows,
    columns = seen?.columns(sheet.id) ?? sheet.columns,
    { used } = sheet,
    box = spot.box ?? {
      fromRow: 1,
      fromColumn: 1,
      toRow: Math.max(1, used.rows),
      toColumn: Math.max(1, used.columns),
    }
  const fromRow = madeRow ?? rows.keyAt(box.fromRow),
    toRow = madeRow ?? rows.keyAt(box.toRow),
    fromColumn = madeColumn ?? columns.keyAt(box.fromColumn),
    toColumn = madeColumn ?? columns.keyAt(box.toColumn)
  if (
    fromRow === undefined ||
    toRow === undefined ||
    fromColumn === undefined ||
    toColumn === undefined ||
    boxIn(sheet, { fromRow, toRow, fromColumn, toColumn }) === undefined
  )
    return undefined
  return Schema.decodeUnknownSync(UserText)(areaName(sheet.id, { fromRow, toRow, fromColumn, toColumn }, spot.whole))
}
export const addressOf = (book: WorkbookReader, anchor: UserText): string | undefined => {
  const named = readAreaName(anchor),
    sheet = book.sheets.find((s) => s.id === named?.sheet)
  if (named === undefined) return addressOfDrawing(book, anchor)
  if (sheet === undefined) return undefined
  if (named.whole === 'sheet') return quotedSheet(sheet.name)
  const firstRow = sheet.rows.keyAt(1),
    lastRow = sheet.rows.keyAt(sheet.rows.length),
    firstColumn = sheet.columns.keyAt(1),
    lastColumn = sheet.columns.keyAt(sheet.columns.length)
  if (firstRow === undefined || lastRow === undefined || firstColumn === undefined || lastColumn === undefined)
    return undefined
  const { from: fromRow, to: toRow } = named.rows ?? { from: firstRow, to: lastRow },
    { from: fromColumn, to: toColumn } = named.columns ?? { from: firstColumn, to: lastColumn }
  const box = boxIn(sheet, { fromRow, fromColumn, toRow, toColumn })
  return box === undefined ? undefined : `${quotedSheet(sheet.name)}!${writeBox(box, named.whole)}`
}
function withoutMadeNames(
  address: string,
  seen: Seen | undefined,
  nameOf: (sheet: SheetId) => string | undefined,
): { readonly text: string; readonly rows: RowKey | undefined; readonly columns: ColumnKey | undefined } {
  let rows: RowKey | undefined, columns: ColumnKey | undefined
  const text = address.replace(/\{([A-Za-z_][\w.-]*)\}/g, (all, name: string) => {
    const made = seen?.made.find((m) => m.as === name)
    if (made?.row !== undefined) {
      rows = made.row
      return '1'
    }
    if (made?.column !== undefined) {
      columns = made.column
      return 'A'
    }
    return made?.kind !== 'sheet' || made.sheet === undefined ? all : quotedSheet(nameOf(made.sheet) ?? made.id)
  })
  return { text, rows, columns }
}
