import type { Box } from '../model/address.ts'
import type { ErrorValue } from '../model/cell.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import { failures } from '../values/value.ts'
import { boxOfReference } from './formula-reference.ts'
import type { TableRows, TableWords } from './table-words.ts'

export function tableBox(on: SheetReader, table: Table, { rows, from, to }: TableWords, row: number | undefined): Box | ErrorValue {
  const box = boxOfReference(on, { shape: 'range', area: table.area })
  if (box === undefined) return failures.reference
  const columnCalled = (name: string): number | undefined => {
    const wanted = name.toLowerCase(), column = table.columns.find((c) => c.name.toLowerCase() === wanted)
    return column === undefined ? undefined : on.columns.positionOf(column.column)
  }
  const first = from === undefined ? box.fromColumn : columnCalled(from), last = to === undefined ? box.toColumn : columnCalled(to)
  if (first === undefined || last === undefined) return failures.reference
  const dataFrom = box.fromRow + (table.headings ? 1 : 0), dataTo = box.toRow - (table.totals ? 1 : 0)
  const part = (which: TableRows): readonly [number, number] | ErrorValue => {
    switch (which) {
      case 'all': return [box.fromRow, box.toRow]
      case 'headers': return table.headings ? [box.fromRow, box.fromRow] : failures.reference
      case 'totals': return table.totals ? [box.toRow, box.toRow] : failures.reference
      case 'data': return [dataFrom, dataTo]
      case 'this row': return row === undefined || row < dataFrom || row > dataTo ? failures.value : [row, row]
    }
  }
  let fromRow = Number.POSITIVE_INFINITY, toRow = 0
  for (const which of rows.length === 0 ? ['data' as const] : rows) {
    const found = part(which)
    if ('error' in found) return found
    fromRow = Math.min(fromRow, found[0])
    toRow = Math.max(toRow, found[1])
  }
  return fromRow > toRow ? failures.reference : { fromRow, toRow, fromColumn: Math.min(first, last), toColumn: Math.max(first, last) }
}
