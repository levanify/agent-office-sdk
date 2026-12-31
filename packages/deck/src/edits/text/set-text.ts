import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import { anchorOf } from '../../model/address.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { At, bodyChange, changes, keepsLinks, lostLinks, textAt } from '../../model/targets.ts'
import { replaceStretch, replaceWhole, stretchedFrom } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { saidWords, Words } from '../../model/words.ts'
import { asChanges } from '../undo/put-back.ts'

export const setText = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setText',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Replace styled shape or cell text in part or full. Newline starts a paragraph. Allow links.',
  input: taking({
    at: At.annotate({ description: 'Such as "Slide 3/Title 1", or "Slide 3/Table 4/B2" for a cell' }),
    text: Words,
    part: Schema.optional(TextPart),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (deck, input, context) => {
    const place = textAt(deck, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchOf(place.body, input.part, place.found.mark)
    if (isRefusal(stretch)) return stretch
    const { cell } = place.found,
      said = saidWords(
        input.text,
        anchorOf({ slide: place.slide, shape: place.shape, ...(cell === undefined ? {} : { cell }) }),
        context,
      )
    if (isRefusal(said)) return said
    const isWhole = input.part === undefined && place.found.mark === undefined,
      start = isWhole ? 0 : stretchedFrom(place.body, stretch)
    const body = said.finished(
        isWhole ? replaceWhole(place.body, said.text) : replaceStretch(place.body, stretch, said.text),
        start,
      ),
      lost = lostLinks(deck, place.found, place.body, body)
    return (
      keepsLinks(deck, lost, input.linksMayGo, { linked: said.linked, later: context.later }) ??
      changes(deck, [bodyChange(place, body), ...lost, ...said.linked])
    )
  },
  example: { at: 'Slide 1/Title 1', text: 'Revenue grew 12%' },
})
