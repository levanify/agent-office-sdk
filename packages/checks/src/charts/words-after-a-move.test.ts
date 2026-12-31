import { child, childrenOf, everyElement, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, type ChartAtWork } from './uploaded-chart.ts'

const typed = ['Act', 'Plan', 'Goal']
const words = (w: ChartAtWork, labelTexts: string | null | readonly (string | null)[]) =>
  w.run('setSeries', { series: 1, labelTexts })
function moved(w: ChartAtWork, labelTexts: string | readonly string[] = typed): ChartAtWork {
  w.run('setSeries', { series: 1, labels: { shows: ['value'] }, labelTexts })
  w.run('setSeries', { series: 1, points: [{ point: 2, label: { place: 'centre' } }] })
  return w
}
function second(w: ChartAtWork) {
  const series = [...everyElement(w.again().files().xml)].find((e) => e.name === 'c:ser')
  const label = childrenOf(child(series, 'c:dLbls'), 'c:dLbl').find((e) => child(e, 'c:idx')?.attributes['val'] === '1')
  return {
    text: childrenOf(label, 'c:tx')
      .flatMap((e) => [...everyElement(e)])
      .filter((e) => e.name === 'a:t')
      .flatMap((e) => e.children)
      .join(''),
    place: child(label, 'c:dLblPos')?.attributes['val'],
    value: child(label, 'c:showVal')?.attributes['val'],
    xml: label === undefined ? '' : writeXml(label),
  }
}
it('H14 gives a moved label of a workbook chart its new typed word [cap:TC03]', () => {
  const w = moved(chartIn.sheet())
  expect(second(w)).toMatchObject({ text: 'Plan', place: 'ctr' })
  words(w, ['Act', 'New', 'Goal'])
  expect(second(w)).toMatchObject({ text: 'New', place: 'ctr' })
})
it('H14 shows the number of a moved label when its typed word or all words go [cap:TC03]', () => {
  for (const next of [['Act', null, 'Goal'], null]) {
    const w = moved(chartIn.sheet())
    words(w, next)
    expect(second(w)).toMatchObject({ text: '', place: 'ctr', value: '1' })
  }
})
it('H14 leaves no field for a missing range when typed words replace words from cells [cap:TC03]', () => {
  const w = chartIn.sheet()
  w.run('setCells', { at: 'Sheet1!E2', values: typed.map((name) => [name]) })
  moved(w, 'Sheet1!E2:E4')
  expect(second(w).xml).toContain('CELLRANGE')
  words(w, ['Act', 'New', 'Goal'])
  expect(second(w).xml).not.toContain('CELLRANGE')
  expect(second(w)).toMatchObject({ text: 'New', place: 'ctr' })
})
it('H14 brings a cleared word back to a moved label, also after reopening [cap:TC03]', () => {
  for (const reopened of [false, true]) {
    const before = moved(chartIn.deck({ kind: 'line' }))
    words(before, ['Act', null, 'Goal'])
    const w = reopened ? before.again() : before
    words(w, ['Act', 'New', 'Goal'])
    expect(second(w)).toMatchObject({ text: '[CELLRANGE]', place: 'ctr' })
  }
})
it('H14 keeps a text of its own through new typed words [cap:TC03]', () => {
  const w = moved(chartIn.sheet())
  w.run('setSeries', { series: 1, points: [{ point: 2, label: 'Held' }] })
  words(w, ['Act', 'New', 'Goal'])
  expect(second(w)).toMatchObject({ text: 'Held', place: 'ctr' })
})
