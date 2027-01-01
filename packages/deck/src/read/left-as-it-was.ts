import { readAs, isRefusal, type RawEdit } from '@office/core'
import { Result } from 'effect'
import { foundWords } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { notesOf } from '../model/notes.ts'
import { slidesAt } from '../model/targets.ts'
import { WordsToReplace } from '../model/words-to-replace.ts'

export function leftAsItWas(deck: DeckReader, edits: readonly RawEdit[]): readonly string[] {
  return edits.flatMap(({ edit, ...given }) => {
    const read = edit === 'replaceText' ? readAs(WordsToReplace, given) : undefined
    if (read === undefined || Result.isFailure(read)) return []
    const asked = read.success,
      slides = asked.in === undefined ? deck.slides : slidesAt(deck, asked.in)
    if (isRefusal(slides)) return []
    const held = slides
      .filter((s) => foundWords(notesOf(deck, s.path), asked).length > 0)
      .map((s) => `Slide ${deck.slides.findIndex((e) => e.id === s.id) + 1}`)
    return held.length === 0
      ? []
      : [
          `Speaker notes are not searched. "${asked.find}" is still in the notes of ${held.slice(0, 20).join(', ')}${held.length > 20 ? ` and ${held.length - 20} more` : ''}. setNotes changes them`,
        ]
  })
}
