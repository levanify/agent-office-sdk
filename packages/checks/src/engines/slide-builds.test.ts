import { isRefusal, type Refusal } from '@office/core'
import { decks, type DeckEdit } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('U01 D11 seeks an emphasis after local typed export and restores the same build on redo [cap:SL-39] [cap:CMD-DECK-SET-BUILDS]', () => {
  const context = shelfContext(),
    host = { context: () => context },
    book = decks.create('Sales', host)
  const at = 'Slide 1/Title 1',
    place = at + '/at 500 ms'
  try {
    done(book.edit([{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Regional sales' }]))
    const edit: DeckEdit = {
      edit: 'setBuilds',
      slide: 'Slide 1',
      builds: [
        { at, phase: 'entrance', durationMs: 300 },
        { at, phase: 'emphasis', durationMs: 400 },
      ],
    }
    done(book.edit([edit]))
    const expected = { motion: { scale: 1.15, opacity: 1, atMs: 500 } }
    const read = () => done(book.read({ what: 'content', place })).text?.[0]
    expect(read()).toMatchObject(expected)
    done(book.undo())
    expect(read()).toMatchObject({ motion: { scale: 1, opacity: 1, atMs: 500 } })
    done(book.redo())
    expect(read()).toMatchObject(expected)
    const copy = done(decks.importOffice(done(book.exportOffice()).bytes, 'Motion.pptx', host))
    try {
      expect(done(copy.read({ what: 'content', place })).text?.[0]).toMatchObject(expected)
      expect(
        copy.edit([{ edit: 'setBuilds', slide: 'Slide 1', builds: [{ at, phase: 'emphasis', durationMs: 275 }] }]),
      ).toHaveProperty('refused', 'invalid')
      expect(done(copy.read({ what: 'content', place })).text?.[0]).toMatchObject(expected)
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
