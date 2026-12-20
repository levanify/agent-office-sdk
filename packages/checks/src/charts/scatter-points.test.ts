import { readFile } from 'node:fs/promises'
import { chartTargetAt, drawChart, loadFonts, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seriesPoints } from './points-of-series.ts'
import { chartIn } from './uploaded-chart.ts'

const data = { points: [{ name: 'Long', x: [2, 2, 6], y: [1, 5, 3] }, { name: 'Short', x: [3, 4], y: [2, 4] }] }

it('H07 distinguishes a position absent from one scatter series from a matching X label [cap:TC13]', () => {
  const work = chartIn.deck({ kind: 'scatter', data })
  const before = writeXml(work.files().xml, false)
  const marks = { series: 'Short', points: [{ point: 2, colour: '#123456' }, { point: 3, label: 'Wrong' }] }
  expect(work.ask('setSeries', marks)).toHaveProperty('refused', 'invalid')
  expect(writeXml(work.files().xml, false)).toEqual(before)
  const named = { series: 'Short', points: [{ point: '3', label: 'Tracked' }] }
  const change = work.run('setSeries', named)
  expect(seriesPoints(work.again().chart(), 'Short')).toEqual(['0 label'])
  expect(change.undo()).toBeUndefined()
  expect(seriesPoints(work.again().chart(), 'Short')).toEqual([])
  work.run('setSeries', named)
  work.run('setSeries', named)
  expect(writeXml(work.again().files().xml, false)).toMatch(/<c:dLbl><c:idx val="0".*?Tracked/s)
  expect(seriesPoints(work.again().chart(), 'Long')).toEqual([])
})

it('H14 selects distinct scatter points at duplicate X coordinates after independent axis reversal [cap:TC13]', async () => {
  const work = chartIn.deck({ kind: 'scatter', data })
  expect(work.ask('setSeries', { series: 'Long', points: [{ point: '2', label: 'Ambiguous' }] })).toHaveProperty('refused', 'invalid')
  work.run('setSeries', { series: 'Long', points: [{ point: 2, label: 'Higher' }] })
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const axis of ['x', 'y']) {
    work.run('setAxis', { axis, backwards: true })
    const copy = work.again(), { targets } = drawChart(copy.chart(), { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme())
    expect(targets).toHaveLength(5)
    for (const target of targets) {
      const { x, y, width, height } = target.frame
      expect(chartTargetAt(targets, { x: x + width / 2, y: y + height / 2 })).toEqual(target)
      expect(target.value).toBe(data.points[target.series - 1]?.y[target.point - 1])
    }
    expect(seriesPoints(copy.chart(), 'Long')).toEqual(['1 label'])
    expect(seriesPoints(copy.chart(), 'Short')).toEqual([])
  }
})

it('H16 refuses an out-of-range year position and keeps visible indexing across a hidden row [cap:TC13]', () => {
  const work = chartIn.sheet()
  work.run('setCells', { at: 'Sheet1!A2', values: [['2023'], ['2024'], ['2025']] })
  work.run('setHidden', { rows: ['Sheet1!3:3'], hidden: true })
  const mark = (point: number | string) => ({ series: 'A', points: [{ point, label: 'End' }] })
  expect(work.ask('setSeries', mark(2025))).toHaveProperty('refused', 'invalid')
  expect(work.ask('setSeries', mark('2024'))).toHaveProperty('refused', 'invalid')
  work.run('setSeries', mark('2025'))
  work.run('setSeries', mark(2))
  work.run('setHidden', { rows: ['Sheet1!3:3'], hidden: false })
  expect(seriesPoints(work.again().chart(), 'A')).toEqual(['2 label'])
})
