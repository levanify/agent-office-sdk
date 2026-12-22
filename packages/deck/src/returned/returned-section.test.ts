import { expect, it } from 'vitest'
import { withAttributes } from '@office/ooxml'
import { deck } from '../public.ts'
import { onMain, within } from './by-hand.ts'
import { givenFrom, uploadsOf } from './made-upload.ts'
import { rewrittenByOffice } from './rewritten-by-office.ts'

it('F11 D06 keeps the folded section by native identity when a returned copy repeats its name [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', () => {
  const { liveDeck, takenOver } = uploadsOf(deck)
  const source = liveDeck().does(
    { edit: 'setSection', slides: ['Slide 2'], name: 'Aside', collapsed: true },
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
  )
  const identities = source.deck.sections.map((group) => group.id)
  const byHand = onMain(
    within('p14:section', (entry) =>
      entry.attributes['name'] === 'Aside' ? withAttributes(entry, { name: 'Default Section' }) : entry,
    ),
  )
  for (const variant of ['full', 'clean'] as const) {
    const upload = givenFrom(source, variant),
      returned = rewrittenByOffice(upload.gave, { byHand })
    const result = takenOver(upload, returned)
    expect(result.after.deck.sections.map((group) => group.name)).toEqual([
      'Default Section',
      'Default Section',
      'Default Section',
    ])
    expect(result.after.deck.sections.map((group) => group.id)).toEqual(identities)
    expect(result.after.deck.slides.map((slide) => slide.section)).toEqual(identities)
    expect(result.after.deck.sections.map((group) => group.collapsed === true)).toEqual([false, true, false])
    expect(result.after.deck.tree(result.after.deck.slides[1]?.path ?? '')?.attributes['show']).toBe('0')
  }
})
