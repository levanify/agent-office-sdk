import { defineEdit, isRefusal, refuse } from '@office/core'
import { UpdateInput, updatedLinks } from '@office/draw'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { showInField } from '../../model/link-fields.ts'
import { changedFields, textLinks } from '../../model/linked-text.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const updateLinks = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'updateLinks', role: 'editor', refuses: ['deleted'],
  says: 'Takes the present numbers from the files that the texts of this deck are linked to. A chart takes them when its data is set again',
  input: UpdateInput,
  resolve: (deck, input, context) => {
    const named = textLinks(deck, input.links)
    if (isRefusal(named)) return named
    const next = updatedLinks({ margin: { comments: [], sources: [], links: named }, anchorFor: deck.anchorFor, addressOf: deck.addressOf }, { ...input, links: input.links === 'all' ? 'all' : named.map((l) => l.id) }, context)
    if (isRefusal(next)) return refuse('invalid', next.message)
    return changes([...changedFields(deck, next.links, (body, mark, link) => showInField(body, mark, link.shown)), ...next.links.map((link) => ({ kind: 'link', id: link.id, link }) as const)], next.links.length)
  },
  example: { links: 'all' },
})
