import { at, child, everyElement, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

it('H14 can set labels, ticks and a line when another editor drops the hidden scale extension [cap:TC03]', () => {
  const work = chartIn.deck({
    kind: 'column',
    data: { labels: ['East', 'West'], series: [{ name: 'Revenue', values: [150, 300] }] },
  })
  work.run('addSeries', {
    kind: 'line',
    axis: 'second',
    data: { series: [{ name: 'Margin', format: '0%', values: [0.12, 0.42] }] },
  })
  const axis = { axis: 'values' },
    style = { labels: 'high', marks: 'out', line: '#112233' }
  work.run('setAxis', { ...axis, shown: true, ...style })
  work.run('setAxis', { ...axis, shown: false })
  const axes = (w: ChartAtWork) => [...everyElement(w.again().files().xml)].filter((e) => e.name === 'c:valAx')
  expect(child(axes(work)[0], 'c:delete')?.attributes['val']).toBe('0')
  const stripped = work.altered(
    inXml((xml) => xml.replace(/<c:ext\b[^>]*><ao:hiddenScale\b[^]*?<\/ao:hiddenScale><\/c:ext>/, '')),
  )
  expect(writeXml(stripped.files().xml)).not.toContain('ao:hiddenScale')
  const before = axes(stripped)
  expect(child(before[0], 'c:tickLblPos')?.attributes['val']).toBe('none')
  const bare = stripped.again()
  bare.run('setAxis', { ...axis, shown: true })
  expect(child(axes(bare)[0], 'c:tickLblPos')?.attributes['val']).toBe('none')
  stripped.run('setAxis', { ...axis, shown: true, ...style })
  const after = axes(stripped),
    first = after[0]
  expect(child(first, 'c:tickLblPos')?.attributes['val']).toBe('high')
  expect(child(first, 'c:majorTickMark')?.attributes['val']).toBe('out')
  expect(at(first, 'c:spPr', 'a:ln', 'a:solidFill', 'a:srgbClr')?.attributes['val']).toBe('112233')
  expect(after).toHaveLength(2)
  expect(after.slice(1).map((e) => writeXml(e))).toEqual(before.slice(1).map((e) => writeXml(e)))
})
