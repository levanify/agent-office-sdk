import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const prices = (labels = [45292, 45299, 45306]) =>
  chartIn.deck({
    kind: 'line',
    data: { labels, labelFormat: 'd mmm yy', series: [{ name: 'Price', values: [30, 35, 34] }] },
  })
const units = (work: ChartAtWork) =>
  writeXml(work.again().files().xml, false).match(/<c:major(?:Time)?Unit [^>]+>/g) ?? []
const base = /<c:baseTimeUnit [^>]+>/

it('H09 saves a 91 day step with its unit after editing weekly prices [cap:TC11]', () => {
  const work = prices()
  const step = work.run('setAxis', { axis: 'labels', byDate: true, every: 91 })
  expect(units(work)).toEqual(['<c:majorUnit val="91"/>', '<c:majorTimeUnit val="days"/>'])
  expect(step.undo()).toBeUndefined()
  expect(units(work)).toEqual([])
})
it('H09 uses the preview calendar when the imported date axis has no base unit [cap:TC11]', () => {
  for (const [labels, unit] of [
    [[45292, 45299, 45306], 'days'],
    [[45292, 45323, 45352], 'months'],
    [[45292, 45658, 46023], 'years'],
  ] as const) {
    const work = prices([...labels]).altered(inXml((xml) => xml.replace(base, '')))
    work.run('setAxis', { axis: 'labels', every: 2 })
    expect(units(work)).toEqual(['<c:majorUnit val="2"/>', '<c:majorTimeUnit val="' + unit + '"/>'])
  }
})
it('H09 respects the stated date base even when the prices are annual [cap:TC11]', () => {
  const work = prices([45292, 45658, 46023]).altered(
    inXml((xml) => xml.replace(base, '<c:baseTimeUnit val="months"/>')),
  )
  work.run('setAxis', { axis: 'labels', every: 6 })
  expect(units(work)).toEqual(['<c:majorUnit val="6"/>', '<c:majorTimeUnit val="months"/>'])
})
it('H09 keeps a monthly override until reset and leaves a numeric step alone [cap:TC11]', () => {
  const work = prices().altered(
    inXml((xml) => xml.replace('</c:dateAx>', '<c:majorUnit val="1"/><c:majorTimeUnit val="months"/></c:dateAx>')),
  )
  work.run('setAxis', { axis: 'labels', every: 3 })
  expect(units(work)).toEqual(['<c:majorUnit val="3"/>', '<c:majorTimeUnit val="months"/>'])
  work.run('setAxis', { axis: 'labels', every: null })
  work.run('setAxis', { axis: 'values', every: 5 })
  expect(units(work)).toEqual(['<c:majorUnit val="5"/>'])
})
it('H09 leaves a foreign date interval unspecified when editing only the chart colours [cap:TC11]', () => {
  const work = prices().altered(inXml((xml) => xml.replace('</c:dateAx>', '<c:majorUnit val="91"/></c:dateAx>')))
  work.run('setChartStyle', { colours: ['#112233'] })
  expect(units(work)).toEqual(['<c:majorUnit val="91"/>'])
})
