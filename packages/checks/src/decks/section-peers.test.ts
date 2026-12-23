import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { filled, reopened } from './try-deck.ts'
import { bothOrders } from './two-authors.ts'

it('A04 D06 assigns a peer insertion to the correct heading in either order of section creation [cap:SL-08] [cap:CMD-DECK-SET-SECTION]', () => {
  const file = filled()
  const start = file.save()
  const review = file.deck.slides[1]?.id
  for (const where of ['start', { after: 'Slide 1' }, { after: 'Slide 2' }, 'end']) {
    const result = bothOrders(
      start,
      [{ edit: 'setSection', slides: ['Slide 2'], name: 'Review', collapsed: true }],
      [{ edit: 'addSlide', where, layout: 'Blank' }],
    )
    if (isRefusal(result)) throw Error(result.message)
    for (const deck of result.ended) {
      if (isRefusal(deck)) throw Error(deck.message)
      const imported = reopened(deck)
      const names = imported.slides.map((slide) => imported.sections.find((group) => group.id === slide.section)?.name)
      const defaults = 'Default Section'
      const expected =
        where === 'start' || (typeof where === 'object' && where.after === 'Slide 1')
          ? [defaults, defaults, 'Review', defaults]
          : where === 'end'
            ? [defaults, 'Review', defaults, defaults]
            : [defaults, 'Review', 'Review', defaults]
      expect(names).toEqual(expected)
      expect(imported.slides[names.findIndex((name) => name === 'Review')]?.id).toBe(review)
    }
    expect(result.same).toBe(true)
  }
})
