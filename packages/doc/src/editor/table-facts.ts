import { child, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { rowsOf } from '../model/flow.ts'
import { readBlockId } from '../model/ids.ts'
import { expressionIn } from '../model/table-values.ts'
import { allSeats } from '../model/table-grid.ts'
import { colourIn } from '../model/theme.ts'
import { points, switchOf, valueOf } from '../model/tree.ts'
import { widthsIn, type InTable } from './table-places.ts'

const flags = [
  ['headingRow', 'Heading row', 'w:firstRow', 0x0020, false],
  ['totalRow', 'Total row', 'w:lastRow', 0x0040, false],
  ['firstColumn', 'First column stands out', 'w:firstColumn', 0x0080, false],
  ['lastColumn', 'Last column stands out', 'w:lastColumn', 0x0100, false],
  ['bandedRows', 'Rows in turns', 'w:noHBand', 0x0200, true],
  ['bandedColumns', 'Columns in turns', 'w:noVBand', 0x0400, true],
] as const
export interface TableFacts {
  readonly expression: string | undefined
  readonly fill: string | undefined
  readonly vertical: 'top' | 'middle' | 'bottom'
  readonly width: number | undefined
  readonly height: number | undefined
  readonly widths: readonly number[]
  readonly style: string
  readonly align: 'left' | 'centre' | 'right'
  readonly headingRows: number
  readonly rowsMayBreak: boolean
  readonly shows: readonly { readonly name: string; readonly says: string; readonly on: boolean }[]
}
export function tableFacts(doc: DocReader, { table, fromRow, fromColumn }: InTable): TableFacts | undefined {
  const id = readBlockId(table),
    e = id === undefined ? undefined : doc.find(id)
  if (e === undefined) return undefined
  const { sheet } = doc.formatting,
    look = child(e, 'w:tblPr'),
    rows = rowsOf(e),
    row = child(rows[fromRow], 'w:trPr'),
    seat = allSeats(e)[fromRow]?.find((s) => s.column <= fromColumn && s.column + s.wide > fromColumn),
    cell = child(seat?.cell, 'w:tcPr'),
    side = valueOf(look, 'w:jc'),
    upright = valueOf(cell, 'w:vAlign'),
    widths = widthsIn(doc, table)
  const shown = child(look, 'w:tblLook'),
    bits = Number.parseInt(shown?.attributes['w:val'] ?? '0000', 16),
    isRepeated = (r: Element): boolean => switchOf(child(r, 'w:trPr'), 'w:tblHeader') === true,
    first = rows.findIndex((r) => !isRepeated(r))
  const isOn = (name: string, bit: number): boolean => {
    const own = shown?.attributes[name]
    return own === undefined ? (bits & bit) !== 0 : own === '1' || own === 'true'
  }
  return {
    expression: seat === undefined ? undefined : expressionIn(seat.cell),
    fill: colourIn(sheet.theme, child(cell, 'w:shd'), 'fill'),
    vertical: upright === 'center' ? 'middle' : upright === 'bottom' ? 'bottom' : 'top',
    width: widths[fromColumn],
    height: points(child(row, 'w:trHeight'), 'w:val'),
    widths,
    style: sheet.style(valueOf(look, 'w:tblStyle'))?.name ?? '',
    align: side === 'center' ? 'centre' : side === 'right' || side === 'end' ? 'right' : 'left',
    headingRows: first < 0 ? rows.length : first,
    rowsMayBreak: switchOf(row, 'w:cantSplit') !== true,
    shows: flags.map(([name, says, inFile, bit, not]) => ({ name, says, on: isOn(inFile, bit) !== not })),
  }
}
