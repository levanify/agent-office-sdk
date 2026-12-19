import { findPlace } from '../model/address.ts'
import { ownedBy } from '../model/carry.ts'
import type { DeckReader } from '../model/deck.ts'

export function contentOf(deck: DeckReader, slide: string, shapes: readonly string[]): string {
  return JSON.stringify(shapes.map((id) => { const shape = findPlace(deck, `${slide}/${id}`)?.shape?.shown; return shape === undefined ? [] : [shape, ...ownedBy(shape).map((path) => (deck.part(path)?.type.endsWith('xml') === true ? deck.tree(path) : path))] }))
}
