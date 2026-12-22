import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { LinkInput } from '@office/draw'
import { anchorOf } from '../../model/address.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { numberShown } from '../../model/linked-number.ts'
import { At, bodyChange, changes, lostLinks, textAt } from '../../model/targets.ts'
import { bodyText, putInside } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { asChanges } from '../undo/put-back.ts'

export const linkTo = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'linkTo',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Link another file’s value into text, an empty shape or an empty cell.',
  input: z.strictObject({
    ...LinkInput.shape,
    at: At.describe('A shape or a cell of a table, such as "Slide 3/Text 2" or "Slide 3/Table 4/B2"'),
    part: TextPart.optional().describe('The words that the number replaces. Left out, an empty box or a whole cell'),
  }),
  resolve: (deck, { at, part, ...asked }, context) => {
    const place = textAt(deck, at)
    if (isRefusal(place)) return place
    const { found, body } = place,
      stretch = stretchOf(body, part, found.mark)
    if (isRefusal(stretch)) return stretch
    if (part === undefined && found.mark === undefined && found.cell === undefined && bodyText(body).trim() !== '')
      return refuse('invalid', `Say which words of ${at} the number replaces, such as "part": { "find": "48.2" }`)
    const number = numberShown(
      context,
      anchorOf({ slide: place.slide, shape: place.shape, ...(found.cell === undefined ? {} : { cell: found.cell }) }),
      asked,
    )
    if (isRefusal(number)) return number
    const next = putInside(body, stretch, number.field)
    return next === undefined
      ? refuse('invalid', 'A linked number stands in one paragraph')
      : changes(deck, [bodyChange(place, next), ...lostLinks(deck, found, body, next), number.change])
  },
  example: { at: 'Slide 1/Title 1', part: { from: 0, to: 0 }, artifact: 'a_1', address: 'Model!C12' },
})
