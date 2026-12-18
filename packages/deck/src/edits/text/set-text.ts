import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { At, bodyChange, changes, keepsLinks, lostLinks, textAt } from '../../model/targets.ts'
import { plainText, replaceStretch, replaceWhole } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { asChanges } from '../undo/put-back.ts'

export const setText = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'setText', role: 'editor', refuses: ['deleted'],
  says: 'Replaces the text of a shape or a table cell, or a part of it. The new text looks like what it replaces. A new line begins a paragraph',
  input: z.strictObject({ at: At.describe('Such as "Slide 3/Title 1", or "Slide 3/Table 4/B2" for a cell'), text: z.string().max(200_000), part: TextPart.optional(), linksMayGo: z.boolean().optional() }),
  resolve: (deck, input) => {
    const place = textAt(deck, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchOf(place.body, input.part, place.found.mark)
    if (isRefusal(stretch)) return stretch
    const text = plainText(input.text), body = input.part === undefined && place.found.mark === undefined ? replaceWhole(place.body, text) : replaceStretch(place.body, stretch, text), lost = lostLinks(deck, place.found, place.body, body)
    return keepsLinks(lost, input.linksMayGo) ?? changes(deck, [bodyChange(place, body), ...lost])
  },
  example: { at: 'Slide 1/Title 1', text: 'Revenue grew 12%' },
})
