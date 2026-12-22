import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { deckPages, read, readDeck, writeDeck, type DeckReader } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { checkPackage, child, everyElement, OfficePackage, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText } from './known-decks.ts'
import { asFile, TryDeck } from './try-deck.ts'

function initial() {
  const file = new TryDeck()
  file.does(
    ...['Opening', 'Aside', 'Results'].map((title) => ({
      edit: 'addSlide',
      layout: 'Title Only',
      title,
      where: 'end',
    })),
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
    { edit: 'setFooter', number: true, date: 'Review day', text: 'Internal' },
  )
  return file
}
const numberFields = (bytes: Uint8Array, count: number) =>
  Array.from({ length: count }, (_, i) => {
    const tree = readXml(slideText(bytes, i + 1))
    return [...everyElement(tree)]
      .filter((e) => e.name === 'a:fld' && e.attributes['type'] === 'slidenum')
      .map((e) => textOf(child(e, 'a:t')))
  })
const labels = (deck: DeckReader) =>
  deck.slides.map((slide) => {
    const ask = { after: undefined, limit: 100, role: 'viewer' } as const
    const rows = read(deck, { ...ask, what: 'outline', place: slide.id })
    if (isRefusal(rows)) throw Error(rows.message)
    const entry = rows.outline?.find((x) => x.title.startsWith('slide number,'))
    if (entry === undefined) return null
    const body = read(deck, { ...ask, what: 'content', place: entry.place })
    if (isRefusal(body)) throw Error(body.message)
    return body.text?.[0]?.text
  })
it('D06 D07 refreshes native slide fields and targeted reader text after reordering skipped slides [cap:SL-09] [cap:CMD-DECK-SET-FOOTER]', () => {
  const file = initial()
  expect(numberFields(asFile(file.deck), 3)).toEqual([['1'], ['2'], ['3']])
  const moved = file.does({ edit: 'moveSlides', slides: ['Slide 3'], where: 'start' })
  expect(numberFields(asFile(file.deck), 3)).toEqual([['1'], ['2'], ['3']])
  expect(labels(file.deck)).toEqual(['1', '2', '3'])
  file.shared.takeBack(moved)
  expect(labels(file.deck)).toEqual(['1', '2', '3'])
  file.shared.replay(moved)
  expect(labels(readDeck(asFile(file.deck)).deck)).toEqual(['1', '2', '3'])
})
it('D06 keeps a date and footer while changing the first slide number and selected labels [cap:SL-09] [cap:CMD-DECK-SET-SLIDE-NUMBERS] [cap:CMD-DECK-SET-FOOTER]', async () => {
  const file = initial()
  const before = asFile(file.deck)
  const numbered = file.tries({
    edit: 'setSlideNumbers',
    slides: ['Slide 1', 'Slide 3'],
    format: 'Page {n} of report',
    start: 9,
  })
  expect(numbered).not.toHaveProperty('refused')
  if (isRefusal(numbered)) throw Error(numbered.message)
  const titles = ['Page 9 of report', '10', 'Page 11 of report']
  expect(labels(file.deck)).toEqual(titles)
  const fonts = await loadFonts((name) => readFile(new URL(name, new URL('../../../draw/fonts/', import.meta.url))))
  const written = (rows: readonly Instruction[]): string =>
    rows.map((item) => (item.kind === 'glyphs' ? item.text : 'inside' in item ? written(item.inside) : '')).join('')
  const page = deckPages(file.deck, fonts)
  for (const [i, label] of titles.entries()) expect(written(page.page(i)?.instructions ?? [])).toContain(label)
  for (const copy of ['full', 'clean'] as const) {
    const { bytes } = writeDeck(file.deck, { copy })
    const office = OfficePackage.open(bytes)
    expect(checkPackage(office)).toEqual([])
    expect(office.xml('ppt/presentation.xml')?.attributes['firstSlideNum']).toBe('9')
    expect(numberFields(bytes, 3)).toEqual([['9'], ['10'], ['11']])
    expect(labels(readDeck(bytes).deck)).toEqual(titles)
    expect(slideText(bytes, 1)).toContain('Internal')
    expect(slideText(bytes, 3)).toContain('Review day')
  }
  const changed = file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'start' },
    { edit: 'duplicateSlide', slide: 'Slide 2', where: 'end' },
    { edit: 'deleteSlides', slides: ['Slide 3'] },
  )
  expect(labels(file.deck)).toEqual(['Page 9 of report', 'Page 10 of report', 'Page 11 of report', 'Page 12 of report'])
  file.shared.takeBack(changed)
  expect(labels(file.deck)).toEqual(titles)
  file.shared.takeBack(numbered)
  expect(asFile(file.deck)).toEqual(before)
  file.shared.replay(numbered)
  expect(labels(file.deck)).toEqual(titles)
})
