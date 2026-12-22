import { defineEdit, isRefusal, refuse } from '@office/core'
import { foundWords } from '@office/draw'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { notesChanges } from '../../model/notes.ts'
import { searchBodies } from '../../model/search-bodies.ts'
import { bodyChange, changes, keepsLinks, lostLinks, slidesAt } from '../../model/targets.ts'
import { bodyText, plainText, replaceStretch } from '../../model/text-body.ts'
import { WordsToReplace } from '../../model/words-to-replace.ts'
import { asChanges } from '../undo/put-back.ts'

export const replaceText = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'replaceText',
  role: 'editor',
  refuses: ['deleted', 'invalid'],
  says: 'Replace text in shapes and cells, preserving styles. Speaker notes require includeNotes.',
  input: WordsToReplace,
  resolve: (deck, input, context) => {
    const slides = input.in === undefined ? deck.slides : slidesAt(deck, input.in)
    if (isRefusal(slides)) return slides
    if (input.in?.some((address, i) => !/^\s*slide\s+\d+\s*$/i.test(address) && address !== slides[i]?.id))
      return refuse('invalid', 'Name whole slides for replacement')
    const list: DeckChange[] = [],
      lost: DeckChange[] = []
    let count = 0
    const text = plainText(input.replacement)
    for (const slide of slides)
      for (const match of searchBodies(deck, slide, input.includeNotes === true)) {
        const before = match.body
        const words = foundWords(bodyText(before), input)
        if (words.length === 0) continue
        count += words.length
        const after = words.reduceRight((body, stretch) => replaceStretch(body, stretch, text), before)
        if (match.kind === 'notes') {
          list.push(...notesChanges(deck, slide.path, () => after, context))
        } else {
          const { found } = match
          list.push(bodyChange({ slide, shape: found.shape, found }, after))
          lost.push(...lostLinks(deck, found, before, after))
        }
      }
    if (list.length === 0)
      return refuse(
        'invalid',
        '"' +
          input.find +
          '" is nowhere on ' +
          (input.in === undefined ? 'the slides of this deck' : 'those slides') +
          (input.includeNotes ? ' or in their speaker notes' : '. Speaker notes are not searched'),
      )
    return (
      keepsLinks(deck, lost, input.linksMayGo, { later: context.later }) ?? changes(deck, [...list, ...lost], count)
    )
  },
  example: { find: 'Click', replacement: 'Press', matchCase: false, wholeWords: false },
})
