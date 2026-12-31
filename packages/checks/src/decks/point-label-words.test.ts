import { saveSnapshot } from '@office/deck'
import { child, everyElement, readXml, textOfBytes, unpackFiles, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, reopened, TryDeck } from './try-deck.ts'

const chart = 'Slide 1/Peers'
function sample(scatter = true) {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addChart',
      on: 'Slide 1',
      kind: scatter ? 'scatter' : 'column',
      name: 'Peers',
      data: scatter
        ? { points: [{ name: 'Group', x: [11.2, 13.9], y: [5, 5], texts: ['11.2x', '13.9x'] }] }
        : { labels: ['Q1', 'Q2'], series: [{ name: 'Group', values: [0, -6] }] },
    },
  )
  return file
}
const set = (f: TryDeck, changes: object) => f.does({ edit: 'setSeries', chart, series: 'Group', ...changes })
function saved(f: TryDeck) {
  const bytes = [...unpackFiles(asFile(f.deck))].find(
    ([name]) => name.startsWith('ppt/charts/') && name.endsWith('.xml'),
  )?.[1]
  if (bytes === undefined) throw Error('Missing chart')
  const xml = readXml(textOfBytes(bytes))
  return [...everyElement(xml)].filter((e) => e.name === 'c:dLbl')
}
const field = (f: TryDeck) =>
  saved(f).map((e) => [...everyElement(e)].find((a) => a.name === 'a:fld')?.attributes['id'])
it('H14 keeps both cell fields when moving one label with equal y values [cap:TC03]', () => {
  const f = sample(),
    before = field(f)
  expect(before).toHaveLength(2)
  expect(new Set(before).size).toBe(2)
  set(f, { points: [{ point: 1, label: { place: 'left' } }] })
  expect(field(f)).toEqual(before)
  expect(saved(f).map((e) => child(e, 'c:dLblPos')?.attributes['val'])[0]).toBe('l')
  const again = new TryDeck(saveSnapshot(reopened(f.deck)))
  set(again, { points: [{ point: 1, label: { place: 'right' } }] })
  expect(field(again)).toEqual(before)
  expect(saved(again).every((e) => writeXml(e).includes('showDataLabelsRange'))).toBe(true)
})
it('H14 applies point ink to the inherited labels and follows replacement text [cap:TC03]', () => {
  const f = sample(false)
  set(f, {
    labelTexts: ['Zero', 'Loss'],
    labels: { place: 'outside_end' },
    points: [1, 2].map((point) => ({ point, label: { words: { colour: '#AA1144' } } })),
  })
  const fields = field(f)
  expect(fields.filter(Boolean)).toHaveLength(2)
  expect(saved(f).every((e) => writeXml(e).includes('AA1144'))).toBe(true)
  const again = new TryDeck(saveSnapshot(reopened(f.deck)))
  set(again, { labelTexts: ['Flat', 'Down'] })
  expect(field(again)).toEqual(fields)
  expect(saved(again).every((e) => writeXml(e).includes('AA1144'))).toBe(true)
})
it('H14 respects an explicit value, custom text and point deletion [cap:TC03]', () => {
  const f = sample()
  set(f, {
    points: [
      { point: 1, label: { shows: ['value'] } },
      { point: 2, label: 'Custom' },
    ],
  })
  expect(field(f)).toEqual([undefined, undefined])
  expect(saved(f).map((e) => child(e, 'c:showVal')?.attributes['val'])[0]).toBe('1')
  set(f, {
    points: [
      { point: 1, label: null },
      { point: 2, label: { place: 'right' } },
    ],
  })
  expect(saved(f).map((e) => child(e, 'c:delete')?.attributes['val'])[0]).toBe('1')
  expect(saved(f).some((e) => writeXml(e).includes('Custom'))).toBe(true)
})
it('H14 keeps an empty cell silent and restores the source after hiding a point [cap:TC03]', () => {
  const f = sample(false)
  set(f, { labels: null })
  set(f, {
    labelTexts: ['', 'Loss'],
    points: [
      { point: 1, label: { place: 'centre' } },
      { point: 2, label: null },
    ],
  })
  expect(saved(f).some((e) => child(e, 'c:showVal')?.attributes['val'] === '1')).toBe(false)
  set(f, { points: [{ point: 2, label: { place: 'centre' } }] })
  expect(field(f).filter(Boolean)).toHaveLength(1)
})
