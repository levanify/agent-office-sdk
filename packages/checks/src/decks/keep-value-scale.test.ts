import { saveSnapshot } from '@office/deck'
import { at, child, everyElement, readXml, textOfBytes, unpackFiles, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, reopened, TryDeck } from './try-deck.ts'

const chart = 'Slide 1/Sales'
function column(kind = 'column') {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    {
      edit: 'addChart',
      on: 'Slide 1',
      name: 'Sales',
      kind,
      data: {
        labels: ['2023', '2024', '2025', '2026'],
        series: [
          { name: 'Revenue', values: [150, 190, 260, 300] },
          { name: 'Fees', values: [5, 6, 8, 9] },
        ],
      },
    },
  )
  return file
}
function margin(f: TryDeck) {
  f.does({
    edit: 'addSeries',
    chart,
    kind: 'line',
    axis: 'second',
    data: { series: [{ name: 'Margin', format: '0%', values: [0.12, 0.35, 0.19, 0.42] }] },
  })
}
const set = (f: TryDeck, axis: string, shown: boolean, more: object = {}) =>
  f.does({ edit: 'setAxis', chart, axis, shown, ...more })
function values(f: TryDeck) {
  const data = [...unpackFiles(asFile(f.deck))].find(([k]) => k.startsWith('ppt/charts/') && k.endsWith('.xml'))?.[1]
  if (!data) throw Error('No chart')
  return [...everyElement(readXml(textOfBytes(data)))].filter((e) => e.name === 'c:valAx')
}
function both(f: TryDeck) {
  const axes = values(f)
  expect(axes).toHaveLength(2)
  expect(axes.map((e) => child(e, 'c:delete')?.attributes['val'])).toEqual(['0', '0'])
  return axes
}
it('H14 keeps the original value scale when columns or stacks get a second one [cap:TC03]', () => {
  for (const kind of ['column', 'stacked_column', 'stacked_with_totals']) {
    const f = column(kind)
    margin(f)
    const first = both(f)[0]
    expect(child(first, 'c:tickLblPos')?.attributes['val'], kind).toBe('none')
    expect(at(first, 'c:spPr', 'a:ln', 'a:noFill'), kind).toBeDefined()
  }
})
it('H14 hides and restores either value axis with its labels, ticks, limits and line [cap:TC03]', () => {
  const f = column()
  margin(f)
  for (const axis of ['values', 'second_values'])
    set(f, axis, true, { least: 0, most: axis === 'values' ? 400 : 0.5, labels: 'high', marks: 'out', line: '#112233' })
  const saved = values(f).map((e) => writeXml(e))
  set(f, 'values', false)
  expect(both(f).map((e) => child(e, 'c:tickLblPos')?.attributes['val'])).toEqual(['none', 'high'])
  set(f, 'second_values', false)
  const again = new TryDeck(saveSnapshot(reopened(f.deck)))
  for (const e of both(again)) {
    for (const name of ['c:tickLblPos', 'c:majorTickMark', 'c:minorTickMark'])
      expect(child(e, name)?.attributes['val']).toBe('none')
    expect(at(e, 'c:spPr', 'a:ln', 'a:noFill')).toBeDefined()
  }
  for (const axis of ['values', 'second_values']) set(again, axis, true)
  expect(values(again).map((e) => writeXml(e))).toEqual(saved)
})
it('H14 keeps single-scale output and explicitly visible scales unchanged', () => {
  const f = column()
  expect(values(f).map((e) => child(e, 'c:delete')?.attributes['val'])).toEqual(['1'])
  set(f, 'values', true)
  const original = values(f).map((e) => writeXml(e))
  margin(f)
  expect(both(f).map((e) => writeXml(e))[0]).toBe(original[0])
})
