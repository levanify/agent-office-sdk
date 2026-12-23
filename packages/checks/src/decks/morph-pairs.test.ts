import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { TryDeck, asFile, changedFile, reopened, idsAndNames } from './try-deck.ts'
import { expect, it } from 'vitest'

function prepared() {
  const book = new TryDeck()
  for (const slide of ['Slide 1', 'Slide 2', 'Slide 3']) {
    book.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
    const shape = { edit: 'addShape', kind: 'rect', position: { x: 100, y: 100, width: 150, height: 80 }, slide }
    book.does(
      { ...shape, name: 'Cost' },
      { ...shape, name: 'Sales' },
      { ...shape, name: '!!Tax' },
      { ...shape, name: 'Margin', kind: 'ellipse' },
    )
  }
  book.does({ edit: 'setNavigation', at: 'Slide 2/Sales', trigger: 'click', action: { slide: 'Slide 3' } })
  return book
}
const first = { from: 'Slide 1/Cost', to: 'Slide 2/Sales', renameBoth: '!!Profit' }
const second = { from: 'Slide 1/Sales', to: 'Slide 2/Cost', renameBoth: '!!Costs' }
const edit = { edit: 'setSlide', slide: 'Slide 2', transition: 'morph', matches: [first, second] }
function detail(deck: DeckReader, place: string) {
  const value = read(deck, { what: 'content', place, role: 'editor', limit: 20, after: undefined })
  return isRefusal(value) ? value : value.text?.[0]
}
it('D06 D12 binds two chosen shape pairs and keeps navigation, stable IDs and original names through undo [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', () => {
  const book = prepared(),
    before = idsAndNames(book.deck)
  const ids = book.shapes(2).map((s) => s.id)
  const applied = book.tries(edit)
  expect(isRefusal(applied)).toBe(false)
  if (isRefusal(applied)) return
  expect(book.shapes(2).map((s) => s.id)).toEqual(ids)
  expect(book.names(1)).toEqual(['!!Profit', '!!Costs', '!!Tax', 'Margin'])
  expect(book.names(2)).toEqual(['!!Costs', '!!Profit', '!!Tax', 'Margin'])
  const after = idsAndNames(book.deck)
  book.shared.takeBack(applied)
  expect(idsAndNames(book.deck)).toBe(before)
  expect(detail(book.deck, 'Slide 2/Sales')).not.toHaveProperty('morph')
  book.shared.replay(applied)
  expect(idsAndNames(book.deck)).toBe(after)
  const copy = reopened(book.deck)
  expect(detail(copy, 'Slide 2/!!Profit')).toMatchObject({
    morph: { from: 'Slide 1/!!Profit', match: 'name' },
    navigation: { click: { slide: 'Slide 3' } },
  })
  expect(detail(copy, 'Slide 2/!!Costs')).toMatchObject({ morph: { from: 'Slide 1/!!Costs', match: 'name' } })
})
it('D06 D12 refuses a conflicting, unrelated, or incomplete morph list without renaming any object [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', () => {
  const book = prepared(),
    before = idsAndNames(book.deck)
  for (const bad of [
    { from: first.from },
    { to: first.to },
    { from: 'Slide 3/Cost' },
    { to: 'Slide 1/Sales' },
    { to: 'Slide 2/Margin' },
    { renameBoth: '!!Tax' },
    { renameBoth: first.renameBoth },
    { renameBoth: '!! ' },
    { renameBoth: 'Costs' },
  ]) {
    expect(book.tries({ ...edit, matches: [first, { ...second, ...bad }] })).toHaveProperty('refused', 'invalid')
    expect(idsAndNames(book.deck)).toBe(before)
  }
  for (const values of [{ transition: 'wipe' }, { layout: 'Blank' }, { matches: [] }]) {
    expect(book.tries({ ...edit, ...values })).toHaveProperty('refused', 'invalid')
    expect(idsAndNames(book.deck)).toBe(before)
  }
  expect(detail(book.deck, 'Slide 2/Sales')).not.toHaveProperty('morph')
})
it('D06 P08 D12 excludes a hidden morph source and leaves the visible object available for a different pairing [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', () => {
  const original = prepared().deck
  const hidden = readDeck(
    changedFile(asFile(original), (path, xml) =>
      path === original.slides[0]?.path ? xml.replace('name="Cost"', 'name="Cost" hidden="1"') : xml,
    ),
  )
  const book = new TryDeck(saveSnapshot(hidden.deck))
  const before = idsAndNames(book.deck)
  expect(book.tries(edit)).toHaveProperty('refused', 'invalid')
  expect(idsAndNames(book.deck)).toBe(before)
  expect(isRefusal(book.tries({ ...edit, matches: [second] }))).toBe(false)
})
