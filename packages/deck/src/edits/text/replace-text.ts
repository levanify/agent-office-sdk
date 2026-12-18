import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { childrenOf } from '@office/ooxml'
import { bodyIn } from '../../model/shape-body.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { shapesOn, textBodyOf } from '../../model/shapes.ts'
import { columnIds, rowIds, tableIn } from '../../model/table-ids.ts'
import { At, bodyChange, changes, keepsLinks, lostLinks, slidesAt } from '../../model/targets.ts'
import { bodyText, plainText, replaceStretch } from '../../model/text-body.ts'
import type { Found } from '../../model/address.ts'
import { asChanges } from '../undo/put-back.ts'

const word = /[\p{L}\p{N}_]/u
export const replaceText = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'replaceText', role: 'editor', refuses: ['deleted'],
  says: 'Finds words everywhere, or on some slides, and replaces them. Their look stays',
  input: z.strictObject({ find: z.string().min(1).max(10_000), replacement: z.string().max(100_000), in: z.array(At).min(1).max(500).optional().describe('Slides. Left out means the whole deck'), matchCase: z.boolean().default(true), wholeWords: z.boolean().default(false), linksMayGo: z.boolean().optional() }),
  resolve: (deck, input) => {
    const slides = input.in === undefined ? deck.slides : slidesAt(deck, input.in)
    if (isRefusal(slides)) return slides
    const wanted = input.matchCase ? input.find : input.find.toLowerCase(), list: DeckChange[] = [], lost: DeckChange[] = []
    let count = 0
    for (const slide of slides) for (const shape of shapesOn(deck.tree(slide.path))) {
      const table = tableIn(shape.shown), columns = table === undefined ? [] : columnIds(table)
      const places: readonly Found[] = table === undefined ? (textBodyOf(shape.element) === undefined ? [] : [{ slide, shape }]) : rowIds(table).flatMap((row, r) => columns.slice(0, childrenOf(childrenOf(table, 'a:tr')[r], 'a:tc').length).map((column) => ({ slide, shape, cell: { row, column } })))
      for (const found of places) {
        const before = bodyIn(shape, found.cell)
        if (before === undefined) continue
        const text = input.matchCase ? bodyText(before) : bodyText(before).toLowerCase(), starts: number[] = []
        for (let at = text.indexOf(wanted); at >= 0; at = text.indexOf(wanted, at + wanted.length)) if (!input.wholeWords || (!word.test(text[at - 1] ?? '') && !word.test(text[at + wanted.length] ?? ''))) starts.push(at)
        if (starts.length === 0) continue
        count += starts.length
        const after = [...starts].reverse().reduce((body, from) => replaceStretch(body, { from, to: from + wanted.length }, plainText(input.replacement)), before)
        list.push(bodyChange({ slide, shape, found }, after))
        lost.push(...lostLinks(deck, found, before, after))
      }
    }
    if (list.length === 0) return refuse('invalid', `"${input.find}" is nowhere in ${input.in === undefined ? 'this deck' : 'those slides'}`)
    return keepsLinks(lost, input.linksMayGo) ?? changes([...list, ...lost], count)
  },
  example: { find: 'Click', replacement: 'Press', matchCase: false, wholeWords: false },
})
