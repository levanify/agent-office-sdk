import { Schema } from 'effect'
import { UserText } from '@office/core'
import { lower } from '@office/draw'
import { quotedSheet, writeBox } from './address.ts'
import { boxIn, cellsIn } from './boxes.ts'
import type { Area } from './cell.ts'
import { TableId, type SheetId } from './ids.ts'
import type { Table } from './sheet-parts.ts'
import type { Pivot } from './pivot-parts.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export const rangeTableId = (sheet: SheetId, area: Area) =>
  Schema.decodeUnknownSync(TableId)(
    `b_Range${sheet.slice(2)}R${area.fromRow}C${area.fromColumn}R${area.toRow}C${area.toColumn}`,
  )

function numbered(heading: string, taken: ReadonlySet<string>): string {
  if (!taken.has(lower(heading))) return heading
  let n = 2
  while (taken.has(lower(`${heading}${n}`))) n++
  return `${heading}${n}`
}
export function rangeSource(sheet: SheetReader, area: Area): Table | undefined {
  const box = boxIn(sheet, area)
  if (box === undefined || box.fromRow >= box.toRow || box.fromColumn >= box.toColumn || cellsIn(box) > 500_000)
    return undefined
  const columns = [],
    names = new Set<string>()
  for (let c = box.fromColumn; c <= box.toColumn; c++) {
    const column = sheet.columns.keyAt(c)
    if (column === undefined) return undefined
    const cell = sheet.cell(area.fromRow, column),
      heading = cell?.typed
    if (cell?.formula !== undefined || typeof heading !== 'string' || heading.trim() === '' || heading.length > 255)
      return undefined
    const name = numbered(heading, names)
    columns.push({ column, name: readUserText(name) })
    names.add(lower(name))
  }
  return {
    id: rangeTableId(sheet.id, area),
    name: readUserText(`${quotedSheet(sheet.name)}!${writeBox(box)}`),
    area,
    headings: true,
    totals: false,
    columns,
    firstColumn: false,
    lastColumn: false,
    rowStripes: false,
    columnStripes: false,
  }
}

export function pivotSource(book: WorkbookReader, pivot: Pivot) {
  const sheet = book.sheet(pivot.source)
  if (sheet === undefined) return undefined
  const table =
    pivot.sourceArea === undefined
      ? sheet.parts.tables.find((item) => item.id === pivot.table)
      : rangeSource(sheet, pivot.sourceArea)
  return table === undefined ? undefined : { sheet, table }
}
