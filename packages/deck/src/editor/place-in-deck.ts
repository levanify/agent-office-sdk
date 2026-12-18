import type { UserText } from '@office/core'
import { besideNumber, type PlaceInFile } from '@office/draw/editor'
import { columnLetters, placeAt, type CellPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { markStretch } from '../model/link-fields.ts'
import { bodyIn } from '../model/shape-body.ts'
import { shapesOn, type ShapeView } from '../model/shapes.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import { bodyText } from '../model/text-body.ts'

function seatIn(shape: ShapeView, cell: CellPlace): readonly [number, number] | undefined {
  const table = tableIn(shape.shown), row = table === undefined ? -1 : rowIds(table).indexOf(cell.row), column = table === undefined ? -1 : columnIds(table).indexOf(cell.column)
  return row < 0 || column < 0 ? undefined : [row, column]
}
export function placeInDeck(deck: DeckReader, at: UserText): PlaceInFile | undefined {
  const place = placeAt(deck, at)
  if (place === undefined) return undefined
  const { slide, shape, cell, mark, notes } = place, number = deck.slides.findIndex((s) => s.id === slide.id), on = `slide ${number + 1}`
  if (shape === undefined) return notes ? { order: [number, Number.MAX_SAFE_INTEGER], names: [on, 'notes'] } : { order: [number], names: [on] }
  const order = [number, shapesOn(deck.tree(slide.path)).findIndex((s) => s.id === shape.id)], name = shape.name === '' ? 'a shape without a name' : shape.name
  if (cell !== undefined) { const seat = seatIn(shape, cell); return seat === undefined ? undefined : { order: [...order, ...seat], names: [on, name, `${columnLetters(seat[1] + 1)}${seat[0] + 1}`] } }
  const body = mark === undefined ? undefined : bodyIn(shape, undefined), stretch = body === undefined || mark === undefined ? undefined : markStretch(body, mark)
  return stretch === undefined ? { order, names: [on, name] } : { order: [...order, stretch.from], names: [on, name], words: besideNumber({ text: bodyText(body), ...stretch }) }
}
