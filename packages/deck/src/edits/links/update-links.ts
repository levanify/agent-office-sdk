import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { LinkedNumber, UpdateInput, updatedLinks } from '@office/draw'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { showInField } from '../../model/link-fields.ts'
import { changedFields } from '../../model/linked-text.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const updateLinks = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'updateLinks',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Takes the present numbers from the files that the texts and the charts of this deck are linked to',
  input: UpdateInput.extend({
    sourceRevisions: z
      .array(z.strictObject({ artifact: LinkedNumber.shape.artifact, revision: z.int().nonnegative() }))
      .min(1)
      .max(500)
      .optional()
      .describe(
        'For named links, require the reviewed revision of every source file. Give each source once. The whole group is refused if a source has changed.',
      ),
  }),
  resolve: (deck, input, context) => {
    const next = updatedLinks(deck, input, context, deck)
    if (isRefusal(next)) return refuse('invalid', next.message, undefined, next.old)
    const { charts = [] } = next,
      { changes: shown, reached: links } = changedFields(deck, next.links, (body, mark, link) =>
        showInField(body, mark, link.shown),
      ),
      [lost] = input.links === 'all' ? [] : next.links.filter((l) => !links.includes(l))
    if (lost !== undefined)
      return refuse(
        'deleted',
        `The number of ${lost.address} is not on a slide any more. Remove the link ${lost.id}, or link the number again`,
      )
    if (links.length + charts.length === 0) return refuse('invalid', 'No linked number here can be updated')
    return changes(
      deck,
      [
        ...shown,
        ...links.map((link) => ({ kind: 'link', id: link.id, link }) as const),
        ...charts.map((step) => ({ kind: 'chart', step }) as const),
      ],
      links.length + charts.length,
    )
  },
  example: { links: 'all' },
})
