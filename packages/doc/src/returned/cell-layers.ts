import { child, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { noLayers } from '../model/formatting.ts'
import { readBorders, readEdges, type Borders, type Edges, type Line } from '../model/lines.ts'
import { layeredParagraph } from '../model/paragraph-format.ts'
import type { StyleLayers, TablePart } from '../model/style-sheet.ts'
import type { Seat } from '../model/table-grid.ts'
import { colourIn } from '../model/theme.ts'
import { isOn, valueOf, wholeOf } from '../model/tree.ts'

export interface GridSize { readonly rows: number; readonly columns: number }
export interface CellDress { readonly inside: StyleLayers; readonly fill: string | undefined; readonly vertical: string; readonly margin: Edges<number>; readonly lines: Edges<Line | undefined> }
const usualMargin: Readonly<Edges<number>> = { top: 0, left: 5.4, bottom: 0, right: 5.4 }
export const tableMargin = (doc: DocReader, table: Element): Edges<number> => {
  const settings = child(table, 'w:tblPr')
  return { ...doc.formatting.sheet.table(valueOf(settings, 'w:tblStyle')).reduce((m, l) => ({ ...m, ...readEdges(child(l.table, 'w:tblCellMar')) }), usualMargin), ...readEdges(child(settings, 'w:tblCellMar')) }
}
export const tableLines = (doc: DocReader, table: Element): Borders => {
  const { theme } = doc.formatting.sheet, settings = child(table, 'w:tblPr')
  return { ...doc.formatting.sheet.table(valueOf(settings, 'w:tblStyle')).filter((l) => l.part === 'wholeTable').reduce<Borders>((all, l) => ({ ...all, ...readBorders(theme, child(l.table, 'w:tblBorders')) }), {}), ...readBorders(theme, child(settings, 'w:tblBorders')) }
}
function sidesOf(borders: Borders, part: TablePart, { row, column, wide }: Seat, size: GridSize): Partial<Edges<Line | undefined>> {
  const rows = /Row|Horz|Cell/.test(part), columns = /Col|Vert|Cell/.test(part), out: { -readonly [K in keyof Edges<Line | undefined>]?: Line | undefined } = {}
  const put = (side: keyof Edges<Line>, outer: boolean, inner: 'insideH' | 'insideV'): void => { const name = outer ? side : inner; if (name in borders) out[side] = borders[name] }
  put('top', rows || row === 0, 'insideH')
  put('bottom', rows || row + 1 >= size.rows, 'insideH')
  put('left', columns || column === 0, 'insideV')
  put('right', columns || column + wide >= size.columns, 'insideV')
  return out
}
export function cellDress(doc: DocReader, table: Element, seat: Seat, size: GridSize): CellDress {
  const { row, column, wide, cell: shown } = seat, { theme } = doc.formatting.sheet
  const settings = child(table, 'w:tblPr'), own = child(shown, 'w:tcPr'), look = child(settings, 'w:tblLook'), bits = wholeOf(look?.attributes['w:val'], 16) ?? 0x4a0, layers = doc.formatting.sheet.table(valueOf(settings, 'w:tblStyle'))
  const on = (name: string, bit: number): boolean => { const own = look?.attributes[`w:${name}`]; return own === undefined ? (bits & bit) !== 0 : isOn(own) }
  const top = on('firstRow', 0x20) && row === 0, bottom = on('lastRow', 0x40) && row === size.rows - 1, left = on('firstColumn', 0x80) && column === 0, right = on('lastColumn', 0x100) && column + wide >= size.columns
  const band = (name: string): number => Math.max(1, layers.reduce((n, l) => wholeOf(valueOf(l.table, name)) ?? n, 1)), odd = (at: number, deep: number): boolean => Math.floor(at / deep) % 2 === 0
  const across = !on('noHBand', 0x200) && !top && !bottom && odd(row - (on('firstRow', 0x20) ? 1 : 0), band('w:tblStyleRowBandSize')), down = !on('noVBand', 0x400) && !left && !right && odd(column - (on('firstColumn', 0x80) ? 1 : 0), band('w:tblStyleColBandSize'))
  const covers: Readonly<Record<TablePart, boolean>> = {
    wholeTable: true, firstRow: top, lastRow: bottom, firstCol: left, lastCol: right, nwCell: top && left, neCell: top && right, swCell: bottom && left, seCell: bottom && right,
    band1Horz: across, band2Horz: !across && !on('noHBand', 0x200) && !top && !bottom, band1Vert: down, band2Vert: !down && !on('noVBand', 0x400) && !left && !right,
  }
  const these = layers.filter((l) => covers[l.part])
  let lines: Partial<Edges<Line | undefined>> = {}, fill: string | undefined, vertical = 'top', margin = tableMargin(doc, table)
  for (const { part, table: whole, cell } of these) {
    lines = { ...lines, ...sidesOf(readBorders(theme, child(whole, 'w:tblBorders')), part, seat, size), ...sidesOf(readBorders(theme, child(cell, 'w:tcBorders')), part, seat, size) }
    if (child(cell, 'w:shd') !== undefined) fill = colourIn(theme, child(cell, 'w:shd'), 'fill')
    vertical = valueOf(cell, 'w:vAlign') ?? vertical
    margin = { ...margin, ...readEdges(child(cell, 'w:tcMar')) }
  }
  lines = { ...lines, ...sidesOf(readBorders(theme, child(settings, 'w:tblBorders')), 'wholeTable', seat, size), ...readBorders(theme, child(own, 'w:tcBorders')) }
  const inside = these.length === 0 ? noLayers : these.reduce<StyleLayers>((under, l) => ({ paragraph: layeredParagraph(under.paragraph, l.paragraph), run: { ...under.run, ...l.run } }), noLayers)
  return { inside, fill: child(own, 'w:shd') === undefined ? fill : colourIn(theme, child(own, 'w:shd'), 'fill'), vertical: valueOf(own, 'w:vAlign') ?? vertical, margin: { ...margin, ...readEdges(child(own, 'w:tcMar')) }, lines: { top: lines.top, left: lines.left, bottom: lines.bottom, right: lines.right } }
}
