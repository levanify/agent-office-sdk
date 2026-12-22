import { isRefusal } from '@office/core'
import { notesOf, read, readDeck, saveSnapshot, shapesOn, type DeckReader } from '@office/deck'
import { readPlacement } from '@office/draw'
import { at, checkPackage, child, numberAt, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, filled, TryDeck } from './try-deck.ts'
import { withSlide } from './known-decks.ts'
const fit = { edit: 'setSlideSize', width: 480, height: 720, orientation: 'portrait', resizePolicy: 'fit' }

function title(deck: DeckReader, place: string) {
  const entries = read(deck, { what: 'outline', place, after: undefined, limit: 50, role: 'editor' })
  if (isRefusal(entries)) throw new Error(entries.message)
  const text = entries.outline?.at(1)?.title ?? ''
  const box = /x ([-\d.]+), y ([-\d.]+), width ([\d.]+), height ([\d.]+)/.exec(text)
  if (!box) throw new Error('Missing layout anchor')
  return box.slice(1).map(Number)
}

it('D03 scales inherited placeholders once for existing and newly created slides [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', () => {
  const file = new TryDeck()
  const add = { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Forecast', notes: 'Remember' }
  file.does(add)
  const expected = title(file.deck, 'Slide 1').map((n, i) => n / 2 + (i === 1 ? 225 : 0))
  file.does(fit, add)
  const bytes = asFile(file.deck)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  const deck = readDeck(bytes).deck
  for (const place of ['Slide 1', 'Slide 2']) {
    const next = title(deck, place)
    expect(next).toHaveLength(4)
    next.forEach((value, i) => expect(value).toBeCloseTo(expected[i] ?? -1, 0))
  }
  expect(deck.slides.map((s) => notesOf(deck, s.path))).toEqual(['Remember', 'Remember'])
})

it('D08 preserves a group child frame and rescales a table on a hidden slide [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', () => {
  const file = filled()
  const shape = (deck: DeckReader, index: number, kind: string) => {
    const item = shapesOn(deck.tree(deck.slides[index]?.path ?? '')).find((s) => s.kind === kind)
    if (item === undefined) throw new Error('Missing ' + kind)
    return item.element
  }
  const group = (deck: DeckReader) => at(shape(deck, 2, 'group'), 'p:grpSpPr', 'a:xfrm')
  const width = (deck: DeckReader) =>
    numberAt(at(shape(deck, 1, 'table'), 'a:graphic', 'a:graphicData', 'a:tbl', 'a:tblGrid', 'a:gridCol'), 'w') ?? 0
  const before = group(file.deck)
  const initial = width(file.deck)
  expect(initial).toBeGreaterThan(0)
  file.does({ edit: 'setSlide', slide: 'Slide 2', hidden: true }, fit)
  const bytes = asFile(file.deck)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  const deck = readDeck(bytes).deck
  expect(width(deck)).toBe(Math.round(initial / 2))
  expect(deck.tree(deck.slides[1]?.path ?? '')?.attributes['show']).toBe('0')
  expect(readPlacement(group(deck)).width).toBeCloseTo(readPlacement(before).width / 2, 3)
  for (const item of ['a:chOff', 'a:chExt']) {
    expect(child(before, item)).toBeDefined()
    expect(child(group(deck), item)).toEqual(child(before, item))
  }
})

it('D08 refuses a locked object on the last slide without changing the first slide [cap:SL-02] [cap:CMD-DECK-SET-SLIDE-SIZE]', () => {
  const file = new TryDeck()
  for (const title of ['First', 'Second']) file.does({ edit: 'addSlide', layout: 'Title Only', title, where: 'end' })
  const bytes = withSlide(asFile(file.deck), 2, (xml) =>
    xml.replace(/<p:cNvSpPr[^>]*?>[\s\S]*?<\/p:cNvSpPr>/, '<p:cNvSpPr><a:spLocks noResize="1"/></p:cNvSpPr>'),
  )
  const locked = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const original = asFile(locked.deck)
  expect(locked.tries(fit)).toMatchObject({ refused: 'not_allowed' })
  expect(asFile(locked.deck)).toEqual(original)
})
