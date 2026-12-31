import { Place, refuse, type Refusal, ownData } from '@office/core'
import { addressOf, anchorOf, findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
const readPlace = ownData(Place)

function at(deck: DeckReader, address: string): Place | Refusal {
  const found = findPlace(deck, address)
  return found === undefined || found.notes === true || found.mark !== undefined
    ? refuse('invalid', 'Choose a slide, or a shape or table cell on it, that is in this deck')
    : readPlace(anchorOf(found))
}
export const slideSelections = { at, address: addressOf } as const
