import { notesOf, readDeck, saveSnapshot } from '@office/deck'
import { at, mapElements, OfficePackage, withAttributes, withChildren, without } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

function related(file: OfficePackage, path: string, kind: string) {
  const links = file.relations(path).filter((r) => !r.external && r.type.endsWith('/' + kind))
  const link = links[0]
  if (link === undefined || links.length !== 1 || !file.has(link.target))
    throw new Error('Expected one ' + kind + ' for ' + path)
  return link
}

function withNotesChart(): TryDeck {
  const draft = new TryDeck()
  draft.does(
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales', notes: 'First note' },
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind: 'column',
      title: 'Growth',
      data: { labels: ['Forecast'], series: [{ name: 'Sales', values: [127] }] },
    },
  )
  const file = OfficePackage.open(asFile(draft.deck))
  const path = related(file, 'ppt/presentation.xml', 'slide').target
  const slide = file.xml(path)
  const notes = related(file, path, 'notesSlide').target
  const page = file.xml(notes)
  const chart = related(file, path, 'chart')
  const frame = at(slide, 'p:cSld', 'p:spTree', 'p:graphicFrame')
  if (!page || !slide || !frame) throw new Error('Missing chart fixture')
  const id = file.relate(notes, chart.type, chart.target)
  const onPage = mapElements(frame, (e) =>
    e.name === 'c:chart' ? withAttributes(e, { 'r:id': id }) : e.name === 'p:cNvPr' ? withAttributes(e, { id: 40 }) : e,
  )
  file.setXml(
    notes,
    mapElements(page, (e) => (e.name === 'p:spTree' ? withChildren(e, [...e.children, onPage]) : e)),
  )
  file.setXml(
    path,
    mapElements(slide, (e) => (e.name === 'p:spTree' ? without(e, 'p:graphicFrame') : e)),
  )
  file.setRelations(
    path,
    file.relations(path).filter((r) => r.id !== chart.id),
  )
  return new TryDeck(saveSnapshot(readDeck(file.save()).deck), { names: 'copy' })
}

it('D06 duplicates the chart and workbook on an imported speaker notes page [cap:SL-01] [cap:CMD-DECK-DUPLICATE-SLIDE]', () => {
  const draft = withNotesChart()
  draft.does({ edit: 'duplicateSlide', slide: 'Slide 1' })
  const bytes = asFile(draft.deck)
  const file = OfficePackage.open(bytes)
  const deck = readDeck(bytes).deck
  const parts = deck.slides.map((s) => {
    const notes = related(file, s.path, 'notesSlide').target
    expect(related(file, notes, 'slide').target).toBe(s.path)
    expect(notesOf(deck, s.path)).toBe('First note')
    const chart = related(file, notes, 'chart')
    expect(file.text(notes)).toContain('r:id="' + chart.id + '"')
    expect(file.text(chart.target)).toContain('127')
    const workbook = related(file, chart.target, 'package').target
    return { notes, chart: chart.target, workbook, master: related(file, notes, 'notesMaster').target }
  })
  expect(parts).toHaveLength(2)
  expect(parts[1]?.master).toBe(parts[0]?.master)
  expect(parts[1]?.notes).not.toBe(parts[0]?.notes)
  expect(parts[1]?.chart).not.toBe(parts[0]?.chart)
  expect(parts[1]?.workbook).not.toBe(parts[0]?.workbook)
})
