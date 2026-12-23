import { notesOf, readDeck } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

function inspect(draft: TryDeck) {
  const bytes = asFile(draft.deck)
  const file = OfficePackage.open(bytes)
  expect(checkPackage(file)).toEqual([])
  const deck = readDeck(bytes).deck
  const target = deck.slides.at(-1)?.path
  const part = (path: string, kind: string) => {
    const relations = file.relations(path).filter((r) => !r.external && r.type.endsWith('/' + kind))
    expect(relations).toHaveLength(1)
    const link = relations[0]
    if (!link || !file.has(link.target)) throw new Error('Missing ' + kind)
    return link.target
  }
  return deck.slides.slice(0, -1).map((s) => {
    const notes = part(s.path, 'notesSlide')
    expect(part(notes, 'slide')).toEqual(s.path)
    expect(part(s.path, 'slide')).toEqual(target)
    const chart = part(s.path, 'chart')
    const book = part(chart, 'package')
    const content = file.bytes(book)
    if (!content) throw new Error('Missing chart workbook')
    const embedded = OfficePackage.open(content)
    const value = notesOf(deck, s.path) === 'Original' ? 127 : 309
    expect(file.text(chart)).toContain('<c:v>' + value + '</c:v>')
    expect(embedded.text('xl/worksheets/sheet1.xml')).toContain('<v>' + value + '</v>')
    return { id: s.id, chart, book, notes, text: notesOf(deck, s.path), layout: part(s.path, 'slideLayout') }
  })
}

it('D06 keeps the chart, workbook, jump and speaker notes independent after move, delete and undo [cap:SL-01] [cap:CMD-DECK-ADD-SLIDE] [cap:CMD-DECK-DUPLICATE-SLIDE] [cap:CMD-DECK-MOVE-SLIDES] [cap:CMD-DECK-DELETE-SLIDES]', () => {
  const draft = new TryDeck()
  const data = (number: number) => ({ labels: ['Forecast'], series: [{ name: 'Sales', values: [number] }] })
  draft.does(
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales', notes: 'Original' },
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Details' },
    { edit: 'addChart', on: 'Slide 1', kind: 'column', title: 'Growth', data: data(127) },
    { edit: 'setHyperlink', at: 'Slide 1/Title 1', to: 'Slide 2' },
    { edit: 'duplicateSlide', slide: 'Slide 1' },
    { edit: 'setNotes', slide: 'Slide 2', text: 'Revised' },
    { edit: 'setChartData', chart: 'Slide 2/Chart 2', data: data(309) },
  )
  const [original, copy] = inspect(draft)
  expect(original?.text).toBe('Original')
  expect(copy?.text).toBe('Revised')
  expect(copy?.layout).toEqual(original?.layout)
  expect(copy?.id).not.toBe(original?.id)
  expect(copy?.chart).not.toBe(original?.chart)
  expect(copy?.book).not.toBe(original?.book)
  expect(copy?.notes).not.toBe(original?.notes)
  draft.does({ edit: 'moveSlides', slides: ['Slide 2'], where: 'start' })
  expect(inspect(draft)).toEqual([copy, original])
  const gone = draft.does({ edit: 'deleteSlides', slides: ['Slide 2'] })
  expect(inspect(draft)).toEqual([copy])
  draft.shared.takeBack(gone)
  expect(inspect(draft)).toEqual([copy, original])
})
