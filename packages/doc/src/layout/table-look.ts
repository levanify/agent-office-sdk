import { child, type Element } from '@office/ooxml'
import { readBorders, readEdges, type Borders, type Edges, type Line } from '../model/lines.ts'
import type { StyleLayers, TableLayer, TablePart } from '../model/style-sheet.ts'
import type { Seat } from '../model/table-grid.ts'
import { colourIn } from '../model/theme.ts'
import { isOn, lengthOf, valueOf, wholeOf } from '../model/tree.ts'
import { layeredParagraph } from '../model/paragraph-format.ts'
import type { LayoutWork } from './layout-work.ts'

export interface CellLook { readonly lines: Edges<Line | undefined>; readonly fill: string | undefined; readonly margin: Edges<number>; readonly vertical: string; readonly inside: StyleLayers }
export interface TableSize { readonly rows: number; readonly columns: number }
interface Parts { readonly firstRow: boolean; readonly lastRow: boolean; readonly firstCol: boolean; readonly lastCol: boolean; readonly rowBands: boolean; readonly columnBands: boolean }
const usualMargin: Readonly<Edges<number>> = { top: 0, left: 5.4, bottom: 0, right: 5.4 }

function partsShown(table: Element): Parts {
  const look = child(child(table, 'w:tblPr'), 'w:tblLook'), bits = wholeOf(look?.attributes['w:val'], 16) ?? 0x4a0
  const on = (name: string, bit: number): boolean => { const own = look?.attributes[`w:${name}`]; return own === undefined ? (bits & bit) !== 0 : isOn(own) }
  return { firstRow: on('firstRow', 0x20), lastRow: on('lastRow', 0x40), firstCol: on('firstColumn', 0x80), lastCol: on('lastColumn', 0x100), rowBands: !on('noHBand', 0x200), columnBands: !on('noVBand', 0x400) }
}
export class TableLook {
  readonly #work: LayoutWork
  readonly #parts: Parts
  readonly #layers: readonly TableLayer[]
  readonly #style: string | undefined
  readonly #own: Borders
  readonly #margin: Edges<number>
  readonly #size: TableSize
  readonly #bands: readonly [number, number]
  constructor(table: Element, size: TableSize, work: LayoutWork) {
    const { sheet } = work.doc.formatting, settings = child(table, 'w:tblPr')
    this.#work = work
    this.#size = size
    this.#parts = partsShown(table)
    this.#style = valueOf(settings, 'w:tblStyle')
    this.#layers = sheet.table(this.#style)
    this.#own = readBorders(sheet.theme, child(settings, 'w:tblBorders'))
    this.#margin = this.#layers.reduce((m, l) => ({ ...m, ...readEdges(child(l.table, 'w:tblCellMar')) }), usualMargin)
    this.#margin = { ...this.#margin, ...readEdges(child(settings, 'w:tblCellMar')) }
    const band = (name: string): number => Math.max(1, this.#layers.reduce((n, l) => wholeOf(valueOf(l.table, name)) ?? n, 1))
    this.#bands = [band('w:tblStyleRowBandSize'), band('w:tblStyleColBandSize')]
  }
  get margin(): Edges<number> { return this.#margin }
  #band(at: number, size: number): 0 | 1 { return Math.floor(at / size) % 2 === 0 ? 0 : 1 }
  #covers(part: TablePart, { row, column, wide }: Seat): boolean {
    const { firstRow, lastRow, firstCol, lastCol, rowBands, columnBands } = this.#parts, top = firstRow && row === 0, bottom = lastRow && row === this.#size.rows - 1, left = firstCol && column === 0, right = lastCol && column + wide >= this.#size.columns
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
  #edges(borders: Borders, part: TablePart, { row, column, wide }: Seat, deep: number): Partial<Edges<Line | undefined>> {
    const rows = /Row|Horz|Cell/.test(part), columns = /Col|Vert|Cell/.test(part), out: { -readonly [K in keyof Edges<Line | undefined>]?: Line | undefined } = {}
    const put = (side: keyof Edges<Line>, outer: boolean, inner: 'insideH' | 'insideV'): void => { const name = outer ? side : inner; if (name in borders) out[side] = borders[name] }
    put('top', rows || row === 0, 'insideH')
    put('bottom', rows || row + deep >= this.#size.rows, 'insideH')
    put('left', columns || column === 0, 'insideV')
    put('right', columns || column + wide >= this.#size.columns, 'insideV')
    return out
  }
  cell(seat: Seat, deep: number): CellLook {
    const { sheet } = this.#work.doc.formatting, { theme } = sheet, own = child(seat.cell, 'w:tcPr'), layers = this.#layers.filter((l) => this.#covers(l.part, seat))
    let lines: Partial<Edges<Line | undefined>> = {}, fill: string | undefined, vertical = 'top', margin = this.#margin
    for (const { part, table, cell } of layers) {
      lines = { ...lines, ...this.#edges(readBorders(theme, child(table, 'w:tblBorders')), part, seat, deep), ...this.#edges(readBorders(theme, child(cell, 'w:tcBorders')), part, seat, deep) }
      const shade = child(cell, 'w:shd')
      if (shade !== undefined) fill = colourIn(theme, shade, 'fill') ?? (shade.attributes['w:fill'] === 'auto' ? undefined : fill)
      vertical = valueOf(cell, 'w:vAlign') ?? vertical
      margin = { ...margin, ...readEdges(child(cell, 'w:tcMar')) }
    }
    const shade = child(own, 'w:shd'), mine = readBorders(theme, child(own, 'w:tcBorders'))
    lines = { ...lines, ...this.#edges(this.#own, 'wholeTable', seat, deep), ...mine }
    if (shade !== undefined) fill = colourIn(theme, shade, 'fill')
    return { lines: { top: lines.top, left: lines.left, bottom: lines.bottom, right: lines.right }, fill, vertical: valueOf(own, 'w:vAlign') ?? vertical, margin: { ...margin, ...readEdges(child(own, 'w:tcMar')) }, inside: this.#inside(layers) }
  }
  #inside(layers: readonly TableLayer[]): StyleLayers {
    const { formatting } = this.#work.doc, { looks } = this.#work.memory, known = looks.get(formatting), key = `${this.#style ?? ''}|${layers.map((l) => l.part).join()}`, found = known?.get(key)
    if (found !== undefined) return found
    const made = layers.reduce<StyleLayers>((under, l) => ({ paragraph: layeredParagraph(under.paragraph, l.paragraph), run: { ...under.run, ...l.run } }), { paragraph: {}, run: {} })
    looks.set(formatting, new Map([...(known ?? []), [key, made]]))
    return made
  }
}
export function columnWidths(table: Element, count: number, room: number, seats: readonly (readonly Seat[])[]): readonly number[] {
  const settings = child(table, 'w:tblPr'), wanted = child(settings, 'w:tblW'), type = wanted?.attributes['w:type'], raw = wanted?.attributes['w:w'] ?? '', percent = type === 'pct' || raw.endsWith('%')
  const grid = (child(table, 'w:tblGrid')?.children ?? []).flatMap((c) => (typeof c === 'string' || c.name !== 'w:gridCol' ? [] : [lengthOf(c.attributes['w:w']) ?? 0]))
  const widths = Array.from({ length: count }, (_, i) => grid[i] ?? 0)
  for (const row of seats) for (const { cell, column, wide } of row) {
    const own = child(child(cell, 'w:tcPr'), 'w:tcW'), width = own?.attributes['w:type'] === 'dxa' ? lengthOf(own.attributes['w:w']) ?? 0 : 0, there = widths.slice(column, column + wide).reduce((a, b) => a + b, 0)
    if (width <= 0 || (there > 0 && width - there < 2)) continue
    for (let i = column; i < column + wide; i++) widths[i] = there > 0 ? ((widths[i] ?? 0) * width) / there : width / wide
  }
  const missing = widths.filter((w) => w <= 0).length, sum = widths.reduce((a, b) => a + b, 0), filled = widths.map((w) => (w > 0 ? w : Math.max(12, (room - sum) / Math.max(1, missing)))), total = filled.reduce((a, b) => a + b, 0)
  const share = percent ? (raw.endsWith('%') ? Number.parseFloat(raw) / 100 : (wholeOf(raw) ?? 5000) / 5000) * room : undefined
  return share === undefined || share <= 0 || Math.abs(share - total) < 1 ? filled : filled.map((w) => (w * share) / total)
}
