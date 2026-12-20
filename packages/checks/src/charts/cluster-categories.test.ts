import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { expect, it } from 'vitest'
import { seriesPoints } from './points-of-series.ts'
import { chartIn } from './uploaded-chart.ts'

const quarters = (first: string, second: string) => ({
  labels: ['Q1', 'Q2', 'Q1', 'Q2'], outerLabels: [[first, null, second, null]],
  series: [{ name: 'A', values: [1, 2, 3, 4] }, { name: 'B', values: [5, 6, 7, 8] }],
})

it('H07 expands sparse year headings for inspecting and selecting repeated quarters [cap:TC03]', () => {
  const work = chartIn.deck({ data: quarters('FY24', 'FY25') }).again()
  expect(work.says().rows.map((r) => r[0])).toEqual(['FY24 Q1', 'FY24 Q2', 'FY25 Q1', 'FY25 Q2'])
  expect(work.ask('setSeries', { series: 'B', points: [{ point: 'Q2', label: 'Ambiguous' }] })).toMatchObject({ refused: 'invalid' })
  work.run('setSeries', { series: 'B', points: [{ point: 'FY25 Q2', label: 'Final' }] })
  expect(seriesPoints(work.again().chart(), 'B')).toEqual(['3 label'])
})

it('H16 keeps a mark with the complete category path when year groups swap [cap:TC03]', () => {
  const work = chartIn.deck({ kind: 'bar', data: quarters('FY24', 'FY25') })
  work.run('setSeries', { series: 'A', points: [{ point: 2, colour: '#B42865', label: 'Actual' }] })
  const change = work.run('setChartData', { data: quarters('FY25', 'FY24') })
  const saved = work.again().chart(), { plot } = saved.spec
  expect(seriesPoints(saved, 'A')).toEqual(['3 colour label'])
  if (plot.kind !== 'axes') throw new Error('Missing bars')
  expect(plot.rows.labels.levels[1]).toEqual(['FY25', null, 'FY24', null])
  expect(change.undo()).toBeUndefined()
  expect(seriesPoints(work.chart(), 'A')).toEqual(['1 colour label'])
})

it('H14 keeps a hidden cluster series out of zero targets and restores the marked row [cap:TC03]', async () => {
  const work = chartIn.sheet()
  work.run('setCells', { at: 'Sheet1!C2', values: [[0]] })
  work.run('setChartStyle', { blanks: 'zero' })
  work.run('setSeries', { series: 'A', points: [{ point: 1, label: 'Key' }] })
  work.run('setHidden', { columns: ['Sheet1!B:B'], hidden: true })
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const opened = work.again(), targets = drawChart(opened.chart(), { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme()).targets
  expect(targets.map((t) => [t.point, t.value])).toEqual([[2, 3], [3, 4]])
  expect(opened.says().rows.every((r) => r.slice(1, -1).every((cell) => cell === 'missing'))).toBe(true)
  expect(opened.says().rows.map((r) => r.at(-1))).toEqual(['0', '3', '4'])
  opened.run('setHidden', { columns: ['Sheet1!B:B'], hidden: false })
  expect(seriesPoints(opened.again().chart(), 'A')).toEqual(['0 label'])
  expect(opened.says().rows[0]).toEqual(['a', '10', '0'])
})

it('H07 repeats headings only when a leaf name needs disambiguation [cap:TC03]', () => {
  const work = chartIn.deck({ data: { ...quarters('FY24', 'FY25'), labels: ['Start', 'Q2', 'Budget', 'Q2'] } })
  expect(work.says().rows.map((r) => r[0])).toEqual(['FY24 Start', 'FY24 Q2', 'FY25 Budget', 'FY25 Q2'])
  const single = chartIn.deck({ data: { ...quarters('FY24', 'FY25'), labels: ['Start', 'Middle', 'Budget', 'End'] } })
  expect(single.again().says().rows.map((r) => r[0])).toEqual(['FY24 Start', 'Middle', 'FY25 Budget', 'End'])
})
