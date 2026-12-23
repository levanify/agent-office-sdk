import { LineSize } from '../model/sheet-parts.ts'
import type { Sheet } from '../model/workbook.ts'
import { badXls } from './xls-container.ts'
import { formulaRecords, records, type Biff } from './xls-records.ts'

interface Group {
  readonly firstRow: number
  readonly lastRow: number
  readonly firstColumn: number
  readonly lastColumn: number
  readonly bytes: Uint8Array
}
function inside(group: Group, row: number, column: number): boolean {
  return row >= group.firstRow && row <= group.lastRow && column >= group.firstColumn && column <= group.lastColumn
}
export function worksheetLayout(data: Biff, start: number, limit: number | undefined, sheet: Sheet) {
  const groups = new Map<number, Group>(),
    hidden = LineSize.parse({ hidden: true, level: 0, folded: false })
  let anchor: Biff | undefined,
    axes = 0
  for (const { type, body } of records(data, start, 16, limit)) {
    if (type === 0x4bc) {
      if (anchor === undefined || anchor.word(20) !== 5 || anchor.byte(22) !== 1)
        badXls('Missing shared formula anchor.')
      const row = anchor.word(0),
        column = anchor.word(2),
        key = row * 256 + column
      const group = {
        firstRow: body.word(0),
        lastRow: body.word(2),
        firstColumn: body.byte(4),
        lastColumn: body.byte(5),
        bytes: body.bytes.subarray(10),
      }
      if (
        groups.has(key) ||
        groups.size >= 65536 ||
        !inside(group, row, column) ||
        anchor.word(23) !== row ||
        anchor.word(25) !== column ||
        group.bytes.length === 0 ||
        group.bytes.length !== body.word(8)
      )
        badXls('Invalid shared formula definition.')
      groups.set(key, group)
    } else if (type === 0x208 && (body.word(12) & 32) !== 0) {
      const key = sheet.rows.keyAt(body.word(0) + 1) ?? badXls('Invalid hidden row.')
      sheet.putRowSize(key, hidden)
    } else if (type === 0x7d && (body.word(8) & 1) !== 0) {
      const first = body.word(0),
        last = Math.min(body.word(2), 255)
      if (first > last || body.word(2) > 256) badXls('Invalid column range.')
      axes += last - first + 1
      if (axes > 65536) badXls('Too many column definitions.')
      for (let i = first; i <= last; i++) {
        const key = sheet.columns.keyAt(i + 1) ?? badXls('Invalid hidden column.')
        sheet.putColumnSize(key, hidden)
      }
    } else if (type === 0x225 && (body.word(0) & 2) !== 0) badXls('The default row height hides all rows.')
    anchor = formulaRecords.has(type) ? body : undefined
  }
  return (body: Biff, row: number, column: number): Uint8Array | undefined => {
    if (body.byte(22) !== 1 || body.word(20) !== 5) return undefined
    const anchorColumn = body.word(25)
    if (anchorColumn >= 256) badXls('Invalid anchor column.')
    const group = groups.get(body.word(23) * 256 + anchorColumn)
    if (group === undefined) return undefined
    if (!inside(group, row, column)) badXls('Shared formula outside its declared group.')
    return group.bytes
  }
}
