import { z } from 'zod'
import { defineEdit, refuse } from '@office/core'
import { linksAt } from '@office/draw'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { freeField } from '../../model/link-fields.ts'
import { changedFields } from '../../model/linked-text.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const removeLink = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'removeLink', role: 'editor', refuses: ['deleted'],
  says: 'Cuts the connection to the other file. The number stays, as if typed',
  input: z.strictObject({ at: At.describe('The place of the linked number, or the ID of the link. A chart keeps the numbers that it shows') }),
  resolve: (deck, { at }) => {
    const links = linksAt(deck, at)
    if (links.length === 0) return refuse('invalid', `There is no linked number at ${at}`)
    return changes([...changedFields(deck, links, freeField), ...links.map(({ id }) => ({ kind: 'link', id }) as const)])
  },
  example: { at: 'Slide 1/Title 1' },
})
