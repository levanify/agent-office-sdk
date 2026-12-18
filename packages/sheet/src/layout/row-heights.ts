import { cosine, layoutText, sine } from '@office/draw'
import { shownValue, type Cell } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { contentOfCell } from './cell-content.ts'
import type { CellLooks } from './cell-looks.ts'
import { paragraphsOf } from './cell-paragraphs.ts'
import { Lines, pixel, sizedLines, type LineSizes } from './lines.ts'
import type { Merges } from './sheet-metrics.ts'

export function tallestLine(looks: CellLooks, sheet: SheetReader, cells: ReadonlyMap<ColumnKey, Cell>, width: (column: number) => number, merged: (column: number) => boolean): number {
  let tallest = 0
  for (const [key, cell] of cells) {
    const look = looks.look(looks.styleOf(0, 0, cell)), { wrap, turn } = look.style.alignment
    if (look.line > tallest) tallest = look.line
    if (!wrap && turn === 0 && cell.rich === undefined) continue
    const column = sheet.columns.positionOf(key), value = shownValue(cell)
    if (column === undefined || value === null || merged(column)) continue
    tallest = Math.max(tallest, heightOf(cell, looks, width(column), sheet.parts.view.zeros))
  }
  return tallest
}
export function heightOf(cell: Cell, looks: CellLooks, width: number, zeros: boolean): number {
  const look = looks.look(looks.styleOf(0, 0, cell)), { wrap, turn } = look.style.alignment, content = contentOfCell(cell, looks, look, undefined, { zeros })
  if (content.kind === 'empty') return look.line
  const paragraphs = paragraphsOf(cell, content, looks, look, { wrap: wrap && content.kind === 'text', align: 'left', scale: 1, colour: undefined, of: undefined })
  if (turn !== 0) {
    const laid = layoutText(paragraphs, { frame: { x: 0, y: 0, width: 0, height: 0 }, wrap: false, anchor: 'top' }, looks.fonts), { across, down } = directionOf(turn)
    return turn === 255 ? look.line * content.shown.text.length : laid.width * Math.abs(down) + laid.height * Math.abs(across) + 3
  }
  return layoutText(paragraphs, { frame: { x: 0, y: 0, width: Math.max(1, width - 3.75), height: 0 }, wrap: wrap && content.kind === 'text', anchor: 'top' }, looks.fonts).height
}
export function directionOf(turn: number): { readonly across: number; readonly down: number } {
  const degrees = turn > 90 ? 90 - turn : turn
  return { across: cosine(degrees), down: -sine(degrees) }
}
const onPixels = (points: number): number => Math.round(points / pixel) * pixel

export class RowHeights {
  readonly #looks: CellLooks
  readonly #sheet: SheetReader
  readonly #tall = new Map<RowKey, number>()
  #seen: { readonly turn: number | undefined; readonly beside: string; readonly merges: object; readonly rows: string; readonly lines: Lines } | undefined
  constructor(looks: CellLooks, sheet: SheetReader) { this.#looks = looks; this.#sheet = sheet }
  readonly now = (columns: Lines, merges: Merges): Lines => {
    const { rows, rowSizes, columnSizes, parts, filledRows, columns: across, rowsTouched } = this.#sheet, known = this.#seen, usual = onPixels(parts.standardHeight), order = JSON.stringify(rows.runs)
    const beside = JSON.stringify([usual, columns.usual, parts.view.zeros, across.runs, [...columnSizes]])
    const keeps = known !== undefined && known.beside === beside && known.merges === parts.merges && (parts.merges.length === 0 || known.rows === order), touched = rowsTouched?.(keeps ? known.turn : undefined)
    const again = touched?.rows ?? filledRows.keys()
    let same = keeps && known.rows === order && touched?.sizes === false
    if (touched?.rows === undefined) this.#tall.clear()
    for (const row of again) {
      const size = rowSizes.get(row), cells = size?.hidden === true || size?.size !== undefined ? undefined : filledRows.get(row), at = rows.positionOf(row), before = this.#tall.get(row)
      const points = cells === undefined || at === undefined ? 0 : tallestLine(this.#looks, this.#sheet, cells, (column) => columns.size(column), (column) => merges.at(at, column) !== undefined), height = points > usual ? onPixels(points) : undefined
      if (height === before) continue
      same = false
      if (height === undefined) this.#tall.delete(row); else this.#tall.set(row, height)
    }
    const lines = same && known !== undefined ? known.lines : this.#lines(usual)
    this.#seen = { turn: touched?.turn, beside, merges: parts.merges, rows: order, lines }
    return lines
  }
  #lines(usual: number): Lines {
    const { rows, rowSizes } = this.#sheet, own: LineSizes[] = [...sizedLines(rowSizes, rows.positionOf, (size) => (size.size === undefined ? usual : onPixels(size.size)))]
    for (const [row, size] of this.#tall) {
      const at = rows.positionOf(row)
      if (at !== undefined) own.push({ at, size })
    }
    return new Lines(rows.length, usual, [...new Map(own.map((o) => [o.at, o])).values()])
  }
}
