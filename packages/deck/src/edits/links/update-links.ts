import { defineEdit, isRefusal, refuse } from '@office/core'
import { UpdateInput, updatedLinks } from '@office/draw'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { showInField } from '../../model/link-fields.ts'
import { changedFields } from '../../model/linked-text.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const updateLinks = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'updateLinks', role: 'editor', refuses: ['deleted'],
  says: 'Takes the present numbers from the files that the texts and the charts of this deck are linked to',
  input: UpdateInput,
  resolve: (deck, input, context) => {
    const next = updatedLinks(deck, input, context, deck)
    if (isRefusal(next)) return refuse('invalid', next.message)
    const { links, charts = [] } = next
    return changes(deck, [...changedFields(deck, links, (body, mark, link) => showInField(body, mark, link.shown)), ...links.map((link) => ({ kind: 'link', id: link.id, link }) as const), ...charts.map((step) => ({ kind: 'chart', step }) as const)], links.length + charts.length)
  },
  example: { links: 'all' },
})
