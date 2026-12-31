import { saveSnapshot } from '@office/deck'
import { child, everyElement, readXml, textOfBytes, unpackFiles, writeXml, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, reopened, TryDeck } from './try-deck.ts'

function made(kind: 'column' | 'scatter'): TryDeck {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind,
      name: 'Peers',
      data:
        kind === 'scatter'
          ? { points: [{ name: 'Group', x: [11.2, 13.9], y: [5, 5], texts: ['11.2x', '13.9x'] }] }
          : { labels: ['Q1', 'Q2'], series: [{ name: 'Group', values: [40, 60] }] },
    },
  )
  return file
}
const change = (file: TryDeck, changes: object) =>
  file.does({ edit: 'setSeries', chart: 'Slide 1/Peers', series: 'Group', ...changes })
const first = (file: TryDeck, label: object | string) => change(file, { points: [{ point: 1, label }] })
function labelOf(file: TryDeck): Element {
  const bytes = [...unpackFiles(asFile(file.deck))].find(
    ([name]) => name.startsWith('ppt/charts/') && name.endsWith('.xml'),
  )?.[1]
  const label = [...everyElement(readXml(textOfBytes(bytes ?? new Uint8Array())))].find((e) => e.name === 'c:dLbl')
  if (label === undefined) throw new Error('The first point has no label of its own')
  return label
}
const placeOf = (file: TryDeck) => child(labelOf(file), 'c:dLblPos')?.attributes['val']
const red = { words: { colour: '#AA1144' } }

it('H14 keeps the place of a moved number label when it is coloured later [cap:TC03]', () => {
  const file = made('column')
  change(file, { labels: { shows: ['value'], place: 'outside_end' } })
  first(file, { place: 'centre' })
  first(file, red)
  expect(placeOf(file)).toBe('ctr')
  expect(writeXml(labelOf(file))).toContain('AA1144')
})
it('H14 keeps the place and the cell words of a moved label when it is coloured after reopening [cap:TC03]', () => {
  const file = made('scatter')
  first(file, { place: 'left' })
  const again = new TryDeck(saveSnapshot(reopened(file.deck)))
  first(again, red)
  expect(placeOf(again)).toBe('l')
  const xml = writeXml(labelOf(again))
  expect(xml).toContain('CELLRANGE')
  expect(xml).toContain('AA1144')
})
it('H14 colours a label with a text of its own [cap:TC03]', () => {
  const file = made('column')
  first(file, 'Best quarter')
  first(file, red)
  const xml = writeXml(labelOf(file))
  expect(xml).toContain('Best quarter')
  expect(xml).toContain('AA1144')
})
it('H14 still moves a label that stands on its own when all labels are moved [cap:TC03]', () => {
  const file = made('column')
  change(file, { labels: { shows: ['value'], place: 'outside_end' } })
  first(file, { place: 'centre' })
  change(file, { labels: { place: 'inside_base' } })
  first(file, red)
  expect(placeOf(file)).toBe('inBase')
})
