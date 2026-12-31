import { child, childrenOf, everyElement, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const names = ['Act', 'Plan', 'Goal']
const cleared = { series: 1, labelTexts: ['Act', null, 'Goal'] }

function deck() {
  const w = chartIn.deck({
    data: { labels: ['A', 'B', 'C'], series: [{ name: 'Sales', values: [41, 45, 53] }] },
  })
  w.run('setSeries', { series: 1, labels: { shows: ['value'] }, labelTexts: names })
  return w
}
function labelAt(w: ChartAtWork, index: string) {
  const series = [...everyElement(w.files().xml)].find((e) => e.name === 'c:ser')
  const label = childrenOf(child(series, 'c:dLbls'), 'c:dLbl').find(
    (e) => child(e, 'c:idx')?.attributes['val'] === index,
  )
  return {
    xml: label === undefined ? '' : writeXml(label),
    place: child(label, 'c:dLblPos')?.attributes['val'],
    value: child(label, 'c:showVal')?.attributes['val'],
  }
}
it('H14 shows the number of a moved label again when its word is cleared [cap:TC03]', () => {
  const w = deck()
  w.run('setSeries', { series: 1, points: [{ point: 2, label: { place: 'centre' } }] })
  w.run('setSeries', cleared)
  const label = labelAt(w.again(), '1')
  expect(label.xml).not.toContain('CELLRANGE')
  expect(label.xml).not.toContain('showDataLabelsRange')
  expect(label).toMatchObject({ place: 'ctr', value: '1' })
  expect(labelAt(w.again(), '0').xml).toContain('CELLRANGE')
})
it('H14 keeps the colour of a label whose word is cleared after reopening [cap:TC03]', () => {
  const first = deck()
  first.run('setSeries', { series: 1, points: [{ point: 2, label: { words: { colour: '#AA1144' } } }] })
  const w = first.again()
  w.run('setSeries', cleared)
  const label = labelAt(w.again(), '1')
  expect(label.xml).not.toContain('CELLRANGE')
  expect(label.xml).toContain('AA1144')
  expect(label.value).toBe('1')
})
it('H14 shows the number again in a chart of a workbook [cap:TC03]', () => {
  const w = chartIn.sheet()
  w.run('setCells', { at: 'Sheet1!E2', values: names.map((name) => [name]) })
  w.run('setSeries', { series: 1, labels: { shows: ['value'] }, labelTexts: 'Sheet1!E2:E4' })
  w.run('setSeries', { series: 1, points: [{ point: 2, label: { place: 'centre' } }] })
  w.run('setSeries', cleared)
  const label = labelAt(w.again(), '1')
  expect(label.xml).not.toContain('CELLRANGE')
  expect(label).toMatchObject({ place: 'ctr', value: '1' })
})
it('H14 keeps a text of its own when the word of the same column is cleared [cap:TC03]', () => {
  const w = deck()
  w.run('setSeries', { series: 1, points: [{ point: 2, label: 'Held' }] })
  w.run('setSeries', cleared)
  expect(labelAt(w.again(), '1').xml).toContain('Held')
})
