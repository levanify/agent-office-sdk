import { child, type Element } from '@office/ooxml'
import { readBorders, readEdges, type Borders, type Edges, type Line } from '../model/lines.ts'
import type { StyleLayers, TablePart } from '../model/style-sheet.ts'
import type { Seat } from '../model/table-grid.ts'
import { TableParts, type TableSize } from '../model/table-parts.ts'
import { colourIn } from '../model/theme.ts'
import { lengthOf, valueOf, wholeOf } from '../model/tree.ts'
import type { LayoutWork } from './layout-work.ts'

export interface CellLook {
  readonly lines: Edges<Line | undefined>
  readonly fill: string | undefined
  readonly margin: Edges<number>
  readonly vertical: string
  readonly inside: StyleLayers
}
interface LookWork {
  readonly doc: Pick<LayoutWork['doc'], 'formatting'>
}
const usualMargin: Readonly<Edges<number>> = { top: 0, left: 5.4, bottom: 0, right: 5.4 }

export class TableLook {
  readonly #work: LookWork
  readonly #parts: TableParts
  readonly #own: Borders
  readonly #margin: Edges<number>
  readonly #size: TableSize
  constructor(table: Element, size: TableSize, work: LookWork) {
    const { sheet } = work.doc.formatting,
      settings = child(table, 'w:tblPr')
    this.#work = work
    this.#size = size
    this.#parts = new TableParts(table, size, work.doc.formatting)
    this.#own = readBorders(sheet.theme, child(settings, 'w:tblBorders'))
    this.#margin = this.#parts.layers.reduce(
      (m, l) => ({ ...m, ...readEdges(child(l.table, 'w:tblCellMar')) }),
      usualMargin,
    )
    this.#margin = { ...this.#margin, ...readEdges(child(settings, 'w:tblCellMar')) }
  }
  get margin(): Edges<number> {
    return this.#margin
  }
  #edges(
    borders: Borders,
    part: TablePart,
    { row, column, wide }: Seat,
    deep: number,
  ): Partial<Edges<Line | undefined>> {
    const rows = /Row|Horz|Cell/.test(part),
      columns = /Col|Vert|Cell/.test(part),
      out: { -readonly [K in keyof Edges<Line | undefined>]?: Line | undefined } = {}
    const put = (side: keyof Edges<Line>, outer: boolean, inner: 'insideH' | 'insideV'): void => {
      const name = outer ? side : inner
      if (name in borders) out[side] = borders[name]
    }
    put('top', rows || row === 0, 'insideH')
    put('bottom', rows || row + deep >= this.#size.rows, 'insideH')
    put('left', columns || column === 0, 'insideV')
    put('right', columns || column + wide >= this.#size.columns, 'insideV')
    return out
  }
  cell(seat: Seat, deep: number): CellLook {
    const { sheet } = this.#work.doc.formatting,
      { theme } = sheet,
      own = child(seat.cell, 'w:tcPr'),
      layers = this.#parts.over(seat)
    let lines: Partial<Edges<Line | undefined>> = {},
      fill: string | undefined,
      vertical = 'top',
      margin = this.#margin
    for (const { part, table, cell } of layers) {
      lines = {
        ...lines,
        ...this.#edges(readBorders(theme, child(table, 'w:tblBorders')), part, seat, deep),
        ...this.#edges(readBorders(theme, child(cell, 'w:tcBorders')), part, seat, deep),
      }
      const shade = child(cell, 'w:shd')
      if (shade !== undefined)
        fill = colourIn(theme, shade, 'fill') ?? (shade.attributes['w:fill'] === 'auto' ? undefined : fill)
      vertical = valueOf(cell, 'w:vAlign') ?? vertical
      margin = { ...margin, ...readEdges(child(cell, 'w:tcMar')) }
    }
    const shade = child(own, 'w:shd'),
      mine = readBorders(theme, child(own, 'w:tcBorders'))
    lines = { ...lines, ...this.#edges(this.#own, 'wholeTable', seat, deep), ...mine }
    if (shade !== undefined) fill = colourIn(theme, shade, 'fill')
    return {
      lines: { top: lines.top, left: lines.left, bottom: lines.bottom, right: lines.right },
      fill,
      vertical: valueOf(own, 'w:vAlign') ?? vertical,
      margin: { ...margin, ...readEdges(child(own, 'w:tcMar')) },
      inside: this.#parts.inside(layers),
    }
  }
}
export function columnWidths(
  table: Element,
  count: number,
  room: number,
  seats: readonly (readonly Seat[])[],
): readonly number[] {
  const settings = child(table, 'w:tblPr'),
    wanted = child(settings, 'w:tblW'),
    type = wanted?.attributes['w:type'],
    raw = wanted?.attributes['w:w'] ?? '',
    percent = type === 'pct' || raw.endsWith('%')
  const grid = (child(table, 'w:tblGrid')?.children ?? []).flatMap((c) =>
    typeof c === 'string' || c.name !== 'w:gridCol' ? [] : [lengthOf(c.attributes['w:w']) ?? 0],
  )
  const widths = Array.from({ length: count }, (_, i) => grid[i] ?? 0)
  for (const row of seats)
    for (const { cell, column, wide } of row) {
      const own = child(child(cell, 'w:tcPr'), 'w:tcW'),
        width = own?.attributes['w:type'] === 'dxa' ? (lengthOf(own.attributes['w:w']) ?? 0) : 0,
        there = widths.slice(column, column + wide).reduce((a, b) => a + b, 0)
      if (width <= 0 || (there > 0 && width - there < 2)) continue
      for (let i = column; i < column + wide; i++)
        widths[i] = there > 0 ? ((widths[i] ?? 0) * width) / there : width / wide
    }
  const missing = widths.filter((w) => w <= 0).length,
    sum = widths.reduce((a, b) => a + b, 0),
    filled = widths.map((w) => (w > 0 ? w : Math.max(12, (room - sum) / Math.max(1, missing)))),
    total = filled.reduce((a, b) => a + b, 0)
  const share = percent
    ? (raw.endsWith('%') ? Number.parseFloat(raw) / 100 : (wholeOf(raw) ?? 5000) / 5000) * room
    : undefined
  return share === undefined || share <= 0 || Math.abs(share - total) < 1
    ? filled
    : filled.map((w) => (w * share) / total)
}
