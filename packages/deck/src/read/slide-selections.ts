import { Schema } from 'effect'
import { Place, refuse, type Refusal } from '@office/core'
import { addressOf, anchorOf, findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'

function at(deck: DeckReader, address: string): Place | Refusal {
  const found = findPlace(deck, address)
  return found === undefined || found.notes === true || found.mark !== undefined
    ? refuse('invalid', 'Choose a slide, or a shape or table cell on it, that is in this deck')
    : Schema.decodeUnknownSync(Place)(anchorOf(found))
}
export const slideSelections = { at, address: addressOf } as const
