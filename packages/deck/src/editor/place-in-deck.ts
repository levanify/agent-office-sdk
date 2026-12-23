import type { UserText } from '@office/core'
import { besideNumber, type PlaceInFile } from '@office/draw/editor'
import { columnLetters, placeAt } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { commentHome, quoteAt } from '../model/comment-anchor.ts'
import { orderInDeck, seatIn } from '../model/file-order.ts'
import { markStretch } from '../model/link-fields.ts'
import { bodyIn } from '../model/shape-body.ts'
import { bodyText } from '../model/text-body.ts'

export function placeInDeck(deck: DeckReader, asked: UserText): PlaceInFile | undefined {
  const at = commentHome(deck, asked),
    place = placeAt(deck, at),
    order = orderInDeck(deck, at)
  if (place === undefined || order === undefined) return undefined
  const quote = quoteAt(deck, at),
    words = quote === undefined ? {} : { words: quote },
    { slide, shape, cell, mark, notes } = place,
    on = `slide ${deck.slides.findIndex((s) => s.id === slide.id) + 1}`
  if (shape === undefined) return { order, names: notes ? [on, 'notes'] : [on] }
  const name = shape.name === '' ? 'a shape without a name' : shape.name
  if (cell !== undefined) {
    const seat = seatIn(shape, cell)
    return seat === undefined
      ? undefined
      : { order, names: [on, name, `${columnLetters(seat[1] + 1)}${seat[0] + 1}`], ...words }
  }
  const body = mark === undefined ? undefined : bodyIn(shape, undefined),
    stretch = body === undefined || mark === undefined ? undefined : markStretch(body, mark)
  return stretch === undefined
    ? { order, names: [on, name], ...words }
    : { order, names: [on, name], words: besideNumber({ text: bodyText(body), ...stretch }) }
}
