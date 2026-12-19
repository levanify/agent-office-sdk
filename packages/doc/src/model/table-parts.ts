import { child, type Element } from '@office/ooxml'
import type { Formatting } from './formatting.ts'
import type { StyleLayers, TableLayer, TablePart } from './style-sheet.ts'
import type { Seat } from './table-grid.ts'
import { isOn, valueOf, wholeOf } from './tree.ts'

export interface TableSize { readonly rows: number; readonly columns: number }
interface Parts { readonly firstRow: boolean; readonly lastRow: boolean; readonly firstCol: boolean; readonly lastCol: boolean; readonly rowBands: boolean; readonly columnBands: boolean }
function partsShown(table: Element): Parts {
  const look = child(child(table, 'w:tblPr'), 'w:tblLook'), bits = wholeOf(look?.attributes['w:val'], 16) ?? 0x4a0
  const on = (name: string, bit: number): boolean => { const own = look?.attributes[`w:${name}`]; return own === undefined ? (bits & bit) !== 0 : isOn(own) }
  return { firstRow: on('firstRow', 0x20), lastRow: on('lastRow', 0x40), firstCol: on('firstColumn', 0x80), lastCol: on('lastColumn', 0x100), rowBands: !on('noHBand', 0x200), columnBands: !on('noVBand', 0x400) }
}
export class TableParts {
  readonly layers: readonly TableLayer[]
  readonly #shown: Parts
  readonly #style: string | undefined
  readonly #formatting: Formatting
  readonly #size: TableSize
  readonly #bands: readonly [number, number]
  constructor(table: Element, size: TableSize, formatting: Formatting) {
    this.#shown = partsShown(table)
    this.#style = valueOf(child(table, 'w:tblPr'), 'w:tblStyle')
    this.#formatting = formatting
    this.#size = size
    this.layers = formatting.sheet.table(this.#style)
    const band = (name: string): number => Math.max(1, this.layers.reduce((n, l) => wholeOf(valueOf(l.table, name)) ?? n, 1))
    this.#bands = [band('w:tblStyleRowBandSize'), band('w:tblStyleColBandSize')]
  }
  over(seat: Seat): readonly TableLayer[] { return this.layers.filter((l) => this.#covers(l.part, seat)) }
  inside(layers: readonly TableLayer[]): StyleLayers { return this.#formatting.inTable(this.#style, layers) }
  #band(at: number, size: number): 0 | 1 { return Math.floor(at / size) % 2 === 0 ? 0 : 1 }
  #covers(part: TablePart, { row, column, wide }: Seat): boolean {
    const { firstRow, lastRow, firstCol, lastCol, rowBands, columnBands } = this.#shown, top = firstRow && row === 0, bottom = lastRow && row === this.#size.rows - 1, left = firstCol && column === 0, right = lastCol && column + wide >= this.#size.columns
    switch (part) {
      case 'wholeTable': return true
      case 'firstRow': return top
      case 'lastRow': return bottom
      case 'firstCol': return left
      case 'lastCol': return right
      case 'nwCell': return top && left
      case 'neCell': return top && right
      case 'swCell': return bottom && left
      case 'seCell': return bottom && right
      case 'band1Horz': case 'band2Horz': return rowBands && !top && !bottom && this.#band(row - (firstRow ? 1 : 0), this.#bands[0]) === (part === 'band1Horz' ? 0 : 1)
      case 'band1Vert': case 'band2Vert': return columnBands && !left && !right && this.#band(column - (firstCol ? 1 : 0), this.#bands[1]) === (part === 'band1Vert' ? 0 : 1)
    }
  }
}
