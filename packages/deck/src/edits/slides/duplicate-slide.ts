import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import { otherDeck, taken } from '../../model/other-deck.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { notesBody, notesOf } from '../../model/notes.ts'
import { copiedSlide } from '../../model/slide-copy.ts'
import { afterWhat, At, changes, slideAt, Where, withStayed } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const duplicateSlide = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'duplicateSlide',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Copy slide, charts, pictures and animations without comments. Match or import layout. Copy notes, hidden objects and chart workbooks only if all editors may edit the source. Report omissions.',
  input: taking({
    slide: At,
    where: Schema.optional(
      Where.annotate({ description: 'Left out means right after it, or at the end for a slide of another deck' }),
    ),
    from: Schema.optional(
      taking({
        artifact: Schema.String.check(Schema.isMinLength(1)),
        revision: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)),
      }),
    ),
  }),
  resolve: (deck, input, context) => {
    const other = input.from === undefined ? undefined : otherDeck(input.from, context)
    if (isRefusal(other)) return other
    const slide = slideAt(other?.deck ?? deck, input.slide)
    if (isRefusal(slide)) return slide
    const after =
      input.where === undefined
        ? other === undefined
          ? slide.id
          : afterWhat(deck, 'end')
        : afterWhat(deck, input.where)
    if (isRefusal(after)) return after
    if (other === undefined) return changes(deck, copiedSlide(deck, deck, slide, after, context))
    const { deck: source, artifact, stayed } = taken(other, slide),
      body =
        stayed.includes('notes') || notesOf(other.deck, slide.path) === ''
          ? undefined
          : notesBody(other.deck, slide.path)
    return withStayed(
      changes(
        deck,
        copiedSlide(deck, source, slide, after, context, {
          artifact,
          notes: body === undefined ? undefined : { body, from: slide.notesFrom ?? artifact },
        }),
      ),
      stayed,
    )
  },
  example: { slide: 'Slide 1' },
})
