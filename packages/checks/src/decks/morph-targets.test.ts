import { isRefusal, type Role } from '@office/core'
import { read, readDeck, type DeckReader } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { it, expect } from 'vitest'
import { asFile, changedFile, reopened, TryDeck } from './try-deck.ts'

function prepared() {
  const book = new TryDeck()
  const rect = { edit: 'addShape', kind: 'rect', position: { x: 10, y: 20, width: 100, height: 50 } }
  for (const slide of ['Slide 1', 'Slide 2']) {
    book.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
    book.does(
      { ...rect, slide, name: '!!Sales' },
      { ...rect, slide, name: slide === 'Slide 1' ? 'Cost' : 'Tax' },
      { ...rect, slide, name: 'Shared', kind: slide === 'Slide 1' ? 'rect' : 'ellipse' },
    )
  }
  book.does({ edit: 'setPosition', shapes: ['Slide 2/!!Sales'], x: 460, width: 200 })
  return book
}
function detail(deck: DeckReader, name: string, role: Role = 'editor') {
  const value = read(deck, { what: 'content', place: 'Slide 2/' + name, role, limit: 20, after: undefined })
  return isRefusal(value) ? value : value.text?.[0]
}
const morph = { edit: 'setSlide', slide: 'Slide 2', transition: 'morph', transitionSpeed: 'slow' }
const paired = { morph: { from: 'Slide 1/!!Sales', match: 'name' } }
const fade = { morph: { from: null, match: 'fade' } }
function part(book: TryDeck) {
  const path = book.deck.slides[1]?.path
  if (path === undefined) throw new Error('Missing destination')
  return OfficePackage.open(asFile(book.deck)).text(path)
}
it('D06 D12 retains an existing wipe fallback when selecting object morph and changing its timing [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', () => {
  const book = prepared()
  book.does({ ...morph, transition: 'wipe' })
  const before = part(book)
  const changed = book.tries(morph)
  expect(isRefusal(changed)).toBe(false)
  if (isRefusal(changed)) return
  expect(part(book)).toContain('http://schemas.microsoft.com/office/powerpoint/2015/09/main')
  expect(part(book)).toMatch(/<mc:Choice[^>]*Requires="p159".*<p159:morph[^>]*option="byObject"/)
  expect(part(book)).toMatch(/<mc:Fallback>.*<p:wipe/)
  book.shared.takeBack(changed)
  expect(part(book)).toBe(before)
  book.shared.replay(changed)
  book.does({ edit: 'setSlide', slide: 'Slide 2', advanceMs: 2400, transitionSpeed: 'med' })
  expect(part(book)?.match(/advTm="2400"/g)).toHaveLength(2)
  expect(part(book)).toMatch(/<mc:Fallback>.*<p:wipe/)
  const copy = reopened(book.deck)
  expect(detail(copy, '!!Sales')).toMatchObject(paired)
  expect(detail(copy, 'Tax')).toMatchObject(fade)
  expect(detail(copy, 'Shared')).toMatchObject(fade)
  book.does({ ...morph, transition: 'none' })
  expect(part(book)).not.toContain('p159:morph')
  expect(detail(book.deck, '!!Sales')).not.toHaveProperty('morph')
})
it('D06 P08 D12 avoids ambiguous matches and hidden objects on the previous slide after file reopening [cap:SL-40] [cap:CMD-DECK-SET-SLIDE]', () => {
  const book = prepared()
  expect(isRefusal(book.tries(morph))).toBe(false)
  expect(part(book)).toMatch(/<mc:Fallback>.*<p:fade/)
  const from = book.deck.slides[0]?.path,
    to = book.deck.slides[1]?.path
  const copy = (path: string | undefined, change: (s: string) => string) =>
    readDeck(changedFile(asFile(book.deck), (p, xml) => (p === path ? change(xml) : xml))).deck
  const duplicate = copy(from, (xml) => xml.replace('name="Cost"', 'name="!!Sales"'))
  expect(detail(duplicate, '!!Sales')).toMatchObject(fade)
  const duplicateArrival = copy(to, (xml) => xml.replace('name="Tax"', 'name="!!Sales"'))
  const id = book.shapes(2).find((s) => s.name === '!!Sales')?.id
  if (id === undefined) throw new Error('Missing shape ID')
  expect(detail(duplicateArrival, id)).toMatchObject(fade)
  const hidden = copy(from, (xml) => xml.replace('name="!!Sales"', 'name="!!Sales" hidden="1"'))
  expect(detail(hidden, '!!Sales', 'viewer')).toMatchObject(fade)
  expect(detail(hidden, '!!Sales', 'editor')).toMatchObject(fade)
  const unrelated = copy(from, (xml) => xml.replace('name="!!Sales"', 'name="Another"'))
  expect(detail(unrelated, '!!Sales')).toMatchObject(fade)
})
