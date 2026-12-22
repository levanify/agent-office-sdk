import { defineInverse, undoWith, type Inverse } from '@office/core'
import { touchesOf } from '../../model/change-touches.ts'
import { applyChanges, checkChanges, DeckChanges } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'

export const putBack: Inverse<DeckReader, Deck, 'putBack', DeckChanges> = defineInverse<DeckReader, Deck>()({
  name: 'putBack',
  version: 1,
  stored: DeckChanges,
  refuses: ['deleted'],
  check: checkChanges,
  touches: touchesOf,
  apply: (deck, edit) => undoWith(putBack, applyChanges(deck, edit)),
})
export const asChanges = {
  version: 1,
  stored: DeckChanges,
  check: checkChanges,
  touches: touchesOf,
  apply: (deck: Deck, edit: DeckChanges) => undoWith(putBack, applyChanges(deck, edit)),
} as const
