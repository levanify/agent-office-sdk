import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { readDeck } from '@office/deck'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { chartFacts } from '@office/draw/editor'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const data = { labels: ['Jan', 'Feb', 'Mar'], series: [{ name: 'Plan', values: [0, null, 6] }, { name: 'Sales', values: [8, null, 4] }] }
const lines = () => chartIn.deck({ kind: 'line', data })
const joined = { series: 'Plan', lineBlanks: 'joined', colour: '#AC2048' }
function panel(work: ChartAtWork) {
  const { deck } = readDeck(work.file()), at = deck.charts.find(work.name)
  if (isRefusal(at)) throw new Error(at.message)
  return chartFacts(deck, at)?.series
}

it('H14 draws a smooth span for one line and a gap for another without fabricating observations [cap:TC10]', async () => {
  const work = lines(), rows = work.says().rows
  work.run('setChartText', { legend: null })
  work.run('setChartStyle', { blanks: 'zero' })
  work.run('setSeries', { ...joined, smooth: true })
  work.run('setSeries', { series: 'Sales', lineBlanks: 'gap', colour: '#28599F' })
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const copy = work.again(), { targets, instructions } = drawChart(copy.chart(), { x: 0, y: 0, width: 600, height: 300 }, fonts, plainTheme())
  const paths = seenIn(instructions).paths
  expect(paths.some((p) => p.stroke === '#AC2048' && p.path.includes('C'))).toBe(true)
  expect(paths.some((p) => p.stroke === '#28599F')).toBe(false)
  expect(targets.map((t) => [t.series, t.point, t.value])).toEqual([[1, 1, 0], [1, 3, 6], [2, 1, 8], [2, 3, 4]])
  expect(copy.says().rows).toEqual(rows)
  expect(copy.says().notes).toEqual(expect.arrayContaining(['1 number is missing, and shown as a gap', '1 number is missing, and shown as a line across the gap', 'Office uses the chart setting for missing values · zero']))
})

it('H09 keeps a line override through reorder and falls back to the native chart setting without metadata [cap:TC10]', () => {
  const work = lines()
  work.run('setSeries', joined)
  work.run('setSeries', joined)
  work.run('setChartStyle', { blanks: 'gap' })
  work.run('moveSeries', { series: 'Plan', to: 2 })
  expect(panel(work)?.[1]).toMatchObject({ name: 'Plan', lineBlanks: 'joined' })
  expect(writeXml(work.again().files().xml, false)).toContain('<c:dispBlanksAs val="gap"')
  const stripped = work.altered(inXml((s) => s.replace(/<ao:memory\b.*?<\/ao:memory>/s, '')))
  expect(stripped.says().notes).toContain('2 numbers are missing, and shown as a gap')
  const change = work.run('setSeries', { series: 'Plan', lineBlanks: null })
  expect(work.again().says().notes).toContain('2 numbers are missing, and shown as a gap')
  expect(change.undo()).toBeUndefined()
  expect(work.again().says().notes).toContain('1 number is missing, and shown as a line across the gap')
})

it('H07 refuses an unsupported interpolation and requires consent to discard a line override [cap:TC10]', () => {
  const work = lines()
  expect(work.ask('setSeries', { ...joined, lineBlanks: 'spline' })).toHaveProperty('refused', 'invalid')
  expect(chartIn.deck({ data }).ask('setSeries', joined)).toHaveProperty('refused', 'not_that_kind')
  work.run('setSeries', joined)
  const change = { series: 'Plan', kind: 'column' }
  expect(work.ask('setSeries', change)).toHaveProperty('refused', 'would_lose')
  expect(panel(work)?.[0]).toMatchObject({ name: 'Plan', lineBlanks: 'joined' })
  work.run('setSeries', { ...change, mayLose: true })
  work.run('setSeries', { series: 'Plan', kind: 'line' })
  expect(work.again().says().notes.some((note) => note.includes('Office uses the chart setting'))).toBe(false)
})
