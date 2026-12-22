import { expect, it } from 'vitest'
import { withAttributes } from '@office/ooxml'
import { deck } from '../public.ts'
import { onMain } from './by-hand.ts'
import { givenFrom, uploadsOf } from './made-upload.ts'
import { rewrittenByOffice } from './rewritten-by-office.ts'
it('F11 D06 accepts a new starting counter from a returned deck and settles once [cap:SL-09] [cap:CMD-DECK-SET-SLIDE-NUMBERS]', () => {
  const { liveDeck, takenOver } = uploadsOf(deck)
  const source = liveDeck().does({ edit: 'setFooter', number: true })
  const upload = givenFrom(source)
  const returned = rewrittenByOffice(upload.gave, {
    byHand: onMain((tree) => withAttributes(tree, { firstSlideNum: 17 })),
  })
  const result = takenOver(upload, returned)
  const current = result.after.deck
  expect(current.tree(current.main)?.attributes['firstSlideNum']).toBe('17')
  expect(current.slides.map((s) => s.id)).toEqual(source.deck.slides.map((s) => s.id))
})
