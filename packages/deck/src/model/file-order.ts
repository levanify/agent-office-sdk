import { placeAt, type CellPlace } from './address.ts'
import type { DeckReader } from './deck.ts'
import { markStretch } from './link-fields.ts'
import { bodyIn } from './shape-body.ts'
import { shapesOn, type ShapeView } from './shapes.ts'
import { columnIds, rowIds, tableIn } from './table-ids.ts'

export function seatIn(shape: ShapeView, cell: CellPlace): readonly [number, number] | undefined {
  const table = tableIn(shape.shown), row = table === undefined ? -1 : rowIds(table).indexOf(cell.row), column = table === undefined ? -1 : columnIds(table).indexOf(cell.column)
  return row < 0 || column < 0 ? undefined : [row, column]
}
export function orderInDeck(deck: DeckReader, at: string): readonly number[] | undefined {
  const place = placeAt(deck, at)
  if (place === undefined) return undefined
  const { slide, shape, cell, mark, notes } = place, number = deck.slides.findIndex((s) => s.id === slide.id)
  if (shape === undefined) return notes ? [number, Number.MAX_SAFE_INTEGER] : [number]
  const on = [number, shapesOn(deck.tree(slide.path)).findIndex((s) => s.id === shape.id)], seat = cell === undefined ? [] : seatIn(shape, cell), body = mark === undefined ? undefined : bodyIn(shape, cell), from = body === undefined || mark === undefined ? undefined : markStretch(body, mark)?.from
  return seat === undefined ? undefined : [...on, ...seat, ...(from === undefined ? [] : [from])]
}
