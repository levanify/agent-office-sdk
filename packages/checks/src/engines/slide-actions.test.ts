import { isRefusal, type Refusal } from '@office/core'
import { decks, type DeckEdit } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('U01 D07 D06 authors a typed sequence, restores the original slide and reopens both triggers [cap:SL-37] [cap:CMD-DECK-SET-NAVIGATION]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = decks.create('Review', host)
  const at = 'Slide 1/Title 1'
  try {
    for (const title of ['Details', 'Second', 'Third'])
      done(book.edit([{ edit: 'addSlide', layout: 'Title Only', where: 'end', title }]))
    const actions: DeckEdit[] = [
      { edit: 'setNavigation', at, trigger: 'click', action: { slide: 'Slide 2' } },
      { edit: 'setNavigation', at, trigger: 'hover', action: { sequence: ['Slide 3', 'Slide 2'] } },
      { edit: 'setNavigation', at: 'Slide 2/Title 1', trigger: 'click', action: { return: true } },
    ]
    const original = done(book.read({ what: 'content', place: at })).text
    done(book.edit(actions))
    const navigation = { click: { slide: 'Slide 2' }, hover: { sequence: ['Slide 3', 'Slide 2'] } }
    expect(done(book.read({ what: 'content', place: at })).text?.[0]).toMatchObject({ navigation })
    done(book.undo())
    expect(done(book.read({ what: 'content', place: at })).text).toEqual(original)
    done(book.redo())
    const copy = done(decks.importOffice(done(book.exportOffice()).bytes, 'Review.pptx', host))
    try {
      expect(done(copy.read({ what: 'content', place: at })).text?.[0]).toMatchObject({ navigation })
      expect(done(copy.read({ what: 'content', place: 'Slide 2/Title 1' })).text?.[0]).toMatchObject({
        navigation: { click: { return: true } },
      })
      expect(
        copy.edit([{ edit: 'setNavigation', at, trigger: 'hover', action: { sequence: ['Slide 3', 'Slide 10'] } }]),
      ).toHaveProperty('refused', 'invalid')
      expect(done(copy.read({ what: 'content', place: at })).text?.[0]).toMatchObject({ navigation })
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
