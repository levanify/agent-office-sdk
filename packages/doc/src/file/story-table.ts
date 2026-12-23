import { child, elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { cellsOf, gridOf, rowsOf } from '../model/flow.ts'
import { readBorders, readEdges, type Borders, type Edges, type Line } from '../model/lines.ts'
import type { StyleLayers, TableLayer } from '../model/style-sheet.ts'
import { allSeats, columnCount, isHiddenRow, type Seat } from '../model/table-grid.ts'
import { TableParts } from '../model/table-parts.ts'
import { colourIn } from '../model/theme.ts'
import { lengthOf, switchOf, valueOf } from '../model/tree.ts'
import type { StoryBlock, StoryCell, StoryRow, StoryTable } from './story-parts.ts'

const sides = ['top', 'left', 'bottom', 'right'] as const
const usualPadding = { top: 0, left: 5.4, bottom: 0, right: 5.4 } as const
export interface StoryTableHost {
  readonly doc: DocReader
  readonly note: (text: string) => void
  readonly blocks: (content: readonly Element[], layers: StyleLayers) => readonly StoryBlock[]
}
export function readStoryTable(table: Element, startsPage: boolean, { doc, note, blocks }: StoryTableHost): StoryTable {
  const { formatting } = doc,
    { theme } = formatting.sheet,
    rows = rowsOf(table),
    seats = allSeats(table),
    count = Math.max(1, columnCount(table)),
    parts = new TableParts(table, { rows: rows.length, columns: count }, formatting),
    settings = child(table, 'w:tblPr'),
    grid = gridOf(table).map((e) => lengthOf(e.attributes['w:w']) ?? 0),
    ownLines = readBorders(theme, child(settings, 'w:tblBorders')),
    ownPadding = readEdges(child(settings, 'w:tblCellMar'))
  const linesOf = (seat: Seat, properties: Element | undefined, end: number, layers: readonly TableLayer[]) => {
    let whole: Borders = {},
      cell: Borders = {}
    for (const layer of layers) {
      whole = { ...whole, ...readBorders(theme, child(layer.table, 'w:tblBorders')) }
      cell = { ...cell, ...readBorders(theme, child(layer.cell, 'w:tcBorders')) }
    }
    whole = { ...whole, ...ownLines }
    cell = { ...cell, ...readBorders(theme, child(properties, 'w:tcBorders')) }
    const line = (side: (typeof sides)[number], outer: boolean, inner: 'insideH' | 'insideV'): Line | undefined =>
      side in cell ? cell[side] : whole[outer ? side : inner]
    return {
      top: line('top', seat.row === 0, 'insideH'),
      left: line('left', seat.column === 0, 'insideV'),
      bottom: line('bottom', end >= rows.length, 'insideH'),
      right: line('right', seat.column + seat.wide >= count, 'insideV'),
    }
  }
  const paddingOf = (properties: Element | undefined, layers: readonly TableLayer[]): Edges<number> =>
    [
      ...layers.map((layer) => readEdges(child(layer.table, 'w:tblCellMar'))),
      ownPadding,
      ...layers.map((layer) => readEdges(child(layer.cell, 'w:tcMar'))),
      readEdges(child(properties, 'w:tcMar')),
    ].reduce<Edges<number>>((under, over) => ({ ...under, ...over }), usualPadding)
  const goesOn = (row: number, column: number): boolean =>
    seats[row]?.some((s) => s.column === column && s.merge === 'goes-on') === true
  const shownIn = (from: number, to: number): number => rows.slice(from, to).filter((row) => !isHiddenRow(row)).length
  const cellOf = (seat: Seat): StoryCell => {
    let end = seat.row + 1
    while (seat.merge === 'start' && goesOn(end, seat.column)) end++
    const layers = parts.over(seat),
      properties = child(seat.cell, 'w:tcPr'),
      stands = valueOf(properties, 'w:vAlign')
    const fill = [...layers.map((layer) => layer.cell), properties].reduce<string | undefined>((under, e) => {
      const shade = child(e, 'w:shd')
      return shade === undefined ? under : colourIn(theme, shade, 'fill')
    }, undefined)
    return {
      column: seat.column,
      wide: seat.wide,
      tall: Math.max(1, shownIn(seat.row, end)),
      fill,
      stands: stands === 'center' ? 'middle' : stands === 'bottom' ? 'bottom' : 'top',
      padding: paddingOf(properties, layers),
      lines: linesOf(seat, properties, end, layers),
      blocks: blocks(elementsOf(seat.cell), parts.inside(layers)),
    }
  }
  const written = rows.flatMap((row, at): readonly StoryRow[] => {
    if (isHiddenRow(row)) return []
    const properties = child(row, 'w:trPr'),
      height = child(properties, 'w:trHeight')
    return [
      {
        heading: switchOf(properties, 'w:tblHeader') === true,
        height: lengthOf(height?.attributes['w:val']),
        exact: height?.attributes['w:hRule'] === 'exact',
        cells: (seats[at] ?? []).filter((seat) => seat.merge !== 'goes-on' || at === 0).map(cellOf),
      },
    ]
  })
  if (written.length < rows.length) note('Hidden table rows were left out.')
  const jc = valueOf(settings, 'w:jc'),
    firstCell = rows[0] === undefined ? undefined : cellsOf(rows[0])[0],
    lead = firstCell === undefined ? undefined : doc.paragraphsOf(firstCell)[0]
  return {
    kind: 'table',
    startsPage: startsPage || (lead !== undefined && formatting.paragraph(lead).pageBreakBefore),
    align: jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left',
    widths: Array.from({ length: count }, (_, i) => Math.max(1, grid[i] ?? 72)),
    rows: written,
  }
}
