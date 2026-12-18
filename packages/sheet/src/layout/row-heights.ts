import { cosine, layoutText, sine } from '@office/draw'
import { shownValue, type Cell } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { contentOfCell } from './cell-content.ts'
import type { CellLooks } from './cell-looks.ts'
import { paragraphsOf } from './cell-paragraphs.ts'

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
