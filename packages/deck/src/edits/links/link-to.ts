import { z } from 'zod'
import { defineEdit, isRefusal, refuse, UserText } from '@office/core'
import { LinkInput, linkFrom, newLink } from '@office/draw'
import { anchorOf } from '../../model/address.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { contentMark } from '../../model/encoding.ts'
import { fieldFor } from '../../model/link-fields.ts'
import { At, bodyChange, changes, lostLinks, textAt } from '../../model/targets.ts'
import { bodyText, putInside } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { bytesOfText } from '@office/ooxml'
import { asChanges } from '../undo/put-back.ts'

export const linkTo = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'linkTo', role: 'editor', refuses: ['deleted'],
  says: 'Shows a number of another file in the place of words, or in an empty box or cell, and keeps the connection to it',
  input: z.strictObject({ ...LinkInput.shape, at: At.describe('A shape or a cell of a table, such as "Slide 3/Text 2" or "Slide 3/Table 4/B2"'), part: TextPart.optional().describe('The words that the number replaces. Left out, an empty box or a whole cell') }),
  resolve: (deck, { at, part, ...asked }, context) => {
    const place = textAt(deck, at)
    if (isRefusal(place)) return place
    const { found, body } = place, stretch = stretchOf(body, part, found.mark)
    if (isRefusal(stretch)) return stretch
    if (part === undefined && found.mark === undefined && found.cell === undefined && bodyText(body).trim() !== '') return refuse('invalid', `Say which words of ${at} the number replaces, such as "part": { "find": "48.2" }`)
    const mark = `t_${contentMark(bytesOfText(context.ids.next()))}`, home = anchorOf({ slide: place.slide, shape: place.shape, ...(found.cell === undefined ? {} : { cell: found.cell }) })
    const link = linkFrom(context, { ...asked, id: newLink(context.ids), at: UserText.parse(`${home}/${mark}`) })
    if (isRefusal(link)) return refuse('invalid', link.message)
    const next = putInside(body, stretch, (settings) => fieldFor(mark, link.shown, settings))
    return next === undefined ? refuse('invalid', 'A linked number stands in one paragraph') : changes([bodyChange(place, next), ...lostLinks(deck, found, body, next), { kind: 'link', id: link.id, link }])
  },
  example: { at: 'Slide 1/Title 1', part: { from: 0, to: 0 }, artifact: 'a_1', address: 'Model!C12' },
})
