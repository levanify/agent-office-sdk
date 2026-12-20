import { readFile } from 'node:fs/promises'
import { chartTargetAt, drawChart, loadFonts, openChart, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const data = { labels: ['A', 'B'], series: [{ name: 'Inside', values: [1, 3] }, { name: 'Outside', values: [2, 1] }] }
const rings = () => chartIn.deck({ kind: 'doughnut', data })
const xml = (work: ChartAtWork) => writeXml(work.files().xml, false)
const holeOf = (work: ChartAtWork) => {
  const { plot } = work.chart().spec
  if (plot.kind !== 'rings') throw new Error('Expected a doughnut')
  return plot.hole
}

it('H14 draws and picks the closed inner ring without dropping the outer series or its pin [cap:TC12]', async () => {
  const work = rings()
  work.run('setChartStyle', { hole: 0, slicePin: { series: 'Outside', point: 1, endAt: 180 } })
  work.run('setChartStyle', { hole: 0 })
  work.run('setChartData', { data: { ...data, series: [data.series[0], { name: 'Outside', values: [1, 1] }] } })
  const copy = work.again(), fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const frame = { x: 0, y: 0, width: 600, height: 300 }
  const { targets } = drawChart(copy.chart(), frame, fonts, plainTheme())
  expect(targets).toHaveLength(4)
  const first = targets.find((t) => t.series === 1 && t.point === 1), outer = targets.find((t) => t.series === 2 && t.point === 1)
  if (first?.radius === undefined || outer?.sector === undefined) throw new Error('Missing ring')
  expect(first.sector?.inner).toBe(0)
  expect(outer.sector.inner).toBeCloseTo(first.radius)
  expect(outer.sector.from + outer.sector.sweep).toBeCloseTo(180)
  const near = { x: first.frame.x + first.radius * 1.001, y: first.frame.y + first.radius * 0.999 }
  expect(chartTargetAt(targets, near)).toEqual(first)
  copy.run('setChartStyle', { hole: 1 })
  expect(chartTargetAt(drawChart(copy.chart(), frame, fonts, plainTheme()).targets, near)).toBeUndefined()
})

it('H09 discloses the one percent native hole and respects changed or stripped Office metadata [cap:TC12]', () => {
  const work = rings()
  work.run('setChartStyle', { hole: 0 })
  expect(xml(work)).toContain('<c:holeSize val="1"')
  expect(holeOf(work.again())).toBe(0)
  expect(work.again().says().notes).toContain('Closed centre · Office shows a 1% hole')
  const changed = work.altered(inXml((s) => s.replace('<c:holeSize val="1"', '<c:holeSize val="28"')))
  expect(holeOf(changed)).toBe(28)
  const stripped = work.altered(inXml((s) => s.replace(/<ao:memory\b.*?<\/ao:memory>/s, '')))
  expect(holeOf(stripped)).toBe(1)
  expect(stripped.says().notes).not.toContain('Closed centre · Office shows a 1% hole')
  expect(stripped.says().rows).toEqual(work.says().rows)
})

it('H07 validates a zero hole separately from invalid native values and restores the radius on undo [cap:TC12]', () => {
  const work = rings()
  for (const hole of [-1, 0.5, 91]) expect(work.ask('setChartStyle', { hole })).toHaveProperty('refused', 'invalid')
  expect(chartIn.deck().ask('setChartStyle', { hole: 0 })).toHaveProperty('refused', 'not_that_kind')
  const reset = work.run('setChartStyle', { hole: 0 })
  const invalid = work.altered(inXml((s) => s.replace('<c:holeSize val="1"', '<c:holeSize val="0"')))
  expect(openChart(invalid.files()).kind).toBe('kept')
  expect(reset.undo()).toBeUndefined()
  expect(holeOf(work.again())).toBe(60)
})
