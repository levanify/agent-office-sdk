import { isRefusal, type Refusal } from '@office/core'
import { decks, type DeckEdit } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('U01 D06 inspects native object morph after local typed export and restores the pair on redo [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = decks.create('Sales', host)
  const place = 'Slide 2/!!Revenue'
  try {
    for (const [i, slide] of ['Slide 1', 'Slide 2'].entries()) {
      done(book.edit([{ edit: 'addSlide', layout: 'Blank', where: 'end' }]))
      done(
        book.edit([
          {
            edit: 'addShape',
            slide,
            kind: 'rect',
            name: '!!Revenue',
            position: { x: 20 + i * 400, y: 80, width: 240, height: 100, rotation: 0, flipH: false, flipV: false },
          },
        ]),
      )
    }
    const edit: DeckEdit = { edit: 'setSlide', slide: 'Slide 2', transition: 'morph' }
    done(book.edit([edit]))
    const expected = { morph: { match: 'name', from: 'Slide 1/!!Revenue' } }
    const read = () => done(book.read({ what: 'content', place })).text?.[0]
    expect(read()).toMatchObject(expected)
    done(book.undo())
    expect(read()).not.toHaveProperty('morph')
    done(book.redo())
    expect(read()).toMatchObject(expected)
    const copy = done(decks.importOffice(done(book.exportOffice()).bytes, 'Motion.pptx', host))
    try {
      expect(done(copy.read({ what: 'content', place })).text?.[0]).toMatchObject(expected)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
