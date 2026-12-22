import type { Formula, Scalar } from '../model/cell.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { Sheet, WorkbookReader } from '../model/workbook.ts'
import { xlsFormula } from './xls-expression.ts'
import { xlsErrors } from './xls-formulas.data.ts'
import { compact, type Biff } from './xls-records.ts'
import { binaryGroups, binaryRecords, binaryText, invalidBinary } from './xlsb-records.ts'

interface Source {
  readonly book: WorkbookReader
  readonly strings: readonly string[]
  readonly sheets: readonly (string | undefined)[]
  readonly styleAt: (index: number) => number
  readonly lost: (reason: string) => undefined
  readonly spend: (characters: number) => void
}
function saved(type: number, body: Biff, strings: readonly string[]): Scalar {
  switch (type) {
    case 1:
      return null
    case 2:
      return compact(body.long(8))
    case 3:
    case 11:
      return { error: xlsErrors.get(body.byte(8)) ?? invalidBinary('Unknown error value.') }
    case 4:
    case 10:
      if (body.byte(8) > 1) invalidBinary('Invalid boolean.')
      return body.byte(8) === 1
    case 5:
    case 9:
      return body.number(8)
    case 6:
    case 8:
      return binaryText(body, 8)
    case 7:
      return strings[body.long(8)] ?? invalidBinary('Unknown shared text.')
    default:
      return invalidBinary('Unsupported cell.')
  }
}
const layout: ReadonlySet<number> = new Set([
  0x23, 0x24, 0x25, 0x26, 0x85, 0x86, 0x89, 0x8a, 0x93, 0x94, 0x98, 0x9a, 0x186, 0x187, 0x1dc, 0x1dd, 0x1de, 0x1df,
  0x1e0, 0x1ee, 0x219, 0x226, 0x227, 0x400, 0x415, 0xc00,
])
export function readBinarySheet(data: Uint8Array, sheet: Sheet, source: Source) {
  const linked = binaryGroups(data)
  const hidden = LineSize.parse({ hidden: true, level: 0, folded: false })
  let state: 'before' | 'reading' | 'after' = 'before'
  let row = -1,
    column = -1,
    axes = 0,
    future = 0
  for (const { type, body } of binaryRecords(data, 0x81, 0x82)) {
    if (type === 0x23) {
      future++
      continue
    }
    if (type === 0x24 && future > 0) {
      future--
      continue
    }
    if (future > 0) continue
    if (type === 0x217) {
      if (body.bytes.length !== 66 || body.long(2) !== 0) invalidBinary('Protected sheets cannot be converted.')
    } else if (type === 0x3c) {
      const first = body.long(0),
        last = body.long(4)
      if (first > last || last > 16383) invalidBinary('Invalid column range.')
      axes += last - first + 1
      if (axes > 65536) invalidBinary('Too many column definitions.')
      if ((body.word(16) & 1) !== 0)
        for (let i = first; i <= last; i++)
          sheet.putColumnSize(sheet.columns.keyAt(i + 1) ?? invalidBinary('Invalid hidden column.'), hidden)
    } else if (type === 0x1e5) {
      if ((body.word(8) & 2) !== 0) invalidBinary('Unsupported hidden worksheet.')
    } else if (type === 0x91 && state === 'before') state = 'reading'
    else if (type === 0x92 && state === 'reading') state = 'after'
    else if (type === 0 && state === 'reading') {
      const next = body.long(0)
      if (next <= row || next >= 1048576) invalidBinary('Invalid row order or size.')
      row = next
      column = -1
      if ((body.byte(11) & 16) !== 0)
        sheet.putRowSize(sheet.rows.keyAt(row + 1) ?? invalidBinary('Invalid hidden row.'), hidden)
    } else if (type >= 1 && type <= 11 && state === 'reading') {
      const next = body.long(0)
      if (row < 0 || next <= column || next >= 16384) invalidBinary('Invalid cell order or size.')
      column = next
      const value = saved(type, body, source.strings)
      let formula: Formula | undefined
      let length = typeof value === 'string' ? value.length : 0
      if (type >= 8) {
        const at = type === 8 ? 12 + length * 2 : type === 9 ? 16 : 9
        const { tokens, shared } = linked(body, at + 2, row, column)
        length += tokens.length
        source.spend(length)
        formula = xlsFormula(
          tokens,
          { book: source.book, sheet, row: row + 1, column: column + 1 },
          { version: 12, shared, sheets: source.sheets, names: [], lost: source.lost },
        )
      } else source.spend(length)
      const r = sheet.rows.keyAt(row + 1) ?? invalidBinary('Invalid row.'),
        c = sheet.columns.keyAt(column + 1) ?? invalidBinary('Invalid column.')
      sheet.putCell(r, c, {
        style: source.styleAt(body.long(4) & 0xffffff),
        typed: formula === undefined ? value : null,
        formula,
        result: formula === undefined ? undefined : { state: 'saved', value },
        rich: undefined,
        spilledFrom: undefined,
      })
    } else if (!layout.has(type) && !(state === 'reading' && [0x31, 0x1aa, 0x1ab].includes(type)))
      invalidBinary('Unsupported worksheet record 0x' + type.toString(16) + '.')
  }
  if (state !== 'after' || future !== 0) invalidBinary('Incomplete worksheet.')
}
