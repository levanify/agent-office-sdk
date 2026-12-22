import { defineEdit, isRefusal, refuse } from '@office/core'
import { foundWords } from '@office/draw'
import { childrenOf } from '@office/ooxml'
import { bodyIn } from '../../model/shape-body.ts'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { shapesOn, textBodyOf } from '../../model/shapes.ts'
import { cellPlace } from '../../model/cells.ts'
import { isCovered } from '../../model/table-cells.ts'
import { columnIds, rowIds, tableIn } from '../../model/table-ids.ts'
import { bodyChange, changes, keepsLinks, lostLinks, slidesAt } from '../../model/targets.ts'
import { bodyText, plainText, replaceStretch } from '../../model/text-body.ts'
import { WordsToReplace } from '../../model/words-to-replace.ts'
import type { Found } from '../../model/address.ts'
import { asChanges } from '../undo/put-back.ts'

export const replaceText = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'replaceText',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Replace styled text on selected or all slides. Use setNotes for notes.',
  input: WordsToReplace,
  resolve: (deck, input, { later }) => {
    const slides = input.in === undefined ? deck.slides : slidesAt(deck, input.in)
    if (isRefusal(slides)) return slides
    const list: DeckChange[] = [],
      lost: DeckChange[] = []
    let count = 0
    for (const slide of slides)
      for (const shape of shapesOn(deck.tree(slide.path))) {
        const table = tableIn(shape.shown),
          columns = table === undefined ? [] : columnIds(table)
        const places: readonly Found[] =
          table === undefined
            ? textBodyOf(shape.element) === undefined
              ? []
              : [{ slide, shape }]
            : rowIds(table).flatMap((row, r) =>
                columns
                  .slice(0, childrenOf(childrenOf(table, 'a:tr')[r], 'a:tc').length)
                  .flatMap((column) =>
                    isCovered(cellPlace(table, { row, column })?.element)
                      ? []
                      : [{ slide, shape, cell: { row, column } }],
                  ),
              )
        for (const found of places) {
          const before = bodyIn(shape, found.cell)
          if (before === undefined) continue
          const words = foundWords(bodyText(before), input)
          if (words.length === 0) continue
          count += words.length
          const after = words.reduceRight(
            (body, stretch) => replaceStretch(body, stretch, plainText(input.replacement)),
            before,
          )
          list.push(bodyChange({ slide, shape, found }, after))
          lost.push(...lostLinks(deck, found, before, after))
        }
      }
    if (list.length === 0)
      return refuse(
        'invalid',
        `"${input.find}" is nowhere on ${input.in === undefined ? 'the slides of this deck' : 'those slides'}. Speaker notes are not searched`,
      )
    return keepsLinks(deck, lost, input.linksMayGo, { later }) ?? changes(deck, [...list, ...lost], count)
  },
  example: { find: 'Click', replacement: 'Press', matchCase: false, wholeWords: false },
})
