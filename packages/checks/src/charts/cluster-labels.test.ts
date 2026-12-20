import { readFile } from 'node:fs/promises'
import { drawChart, loadFonts, plainTheme } from '@office/draw'
import { writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { seenIn } from './drawn-marks.ts'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const data = (first: number) => ({ labels: ['Positive', 'Negative', 'Mixed'], series: [{ name: 'A', values: [first, -23, 31] }, { name: 'B', values: [73, -57, -39] }] })
const align = { alignClusterLabels: true }
const labels = { shows: ['value'], place: 'outside_end' }
const frame = { x: 0, y: 0, width: 720, height: 420 }

it('H14 aligns signed comparisons within each cluster on normal and reversed scales [cap:TC03]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  for (const kind of ['bar', 'column']) for (const backwards of [false, true]) {
    const work = chartIn.deck({ kind, data: data(11) })
    work.run('setChartText', { labels })
    work.run('setAxis', { axis: 'values', least: -100, most: 100, backwards })
    const view = (copy: ChartAtWork) => {
      const { targets, instructions } = drawChart(copy.chart(), frame, fonts, plainTheme()), { texts } = seenIn(instructions)
      const at = (value: number) => {
        const label = texts.find((t) => t.text === String(value))
        if (label === undefined) throw new Error(`Missing label ${value}`)
        const right = (value > 0) !== backwards
        return kind === 'column' ? label.y : label.x + (right ? -1 : 1) * label.width / 2
      }
      return { targets, at }
    }
    const before = view(work)
    expect(before.at(11)).not.toBeCloseTo(before.at(73))
    const change = work.run('setChartStyle', align), after = view(work.again())
    expect(after.targets).toEqual(before.targets)
    for (const [small, large] of [[11, 73], [-23, -57]] as const) {
      expect(after.at(small)).toBeCloseTo(before.at(large))
      expect(after.at(large)).toBeCloseTo(before.at(large))
    }
    for (const value of [31, -39]) expect(after.at(value)).toBeCloseTo(before.at(value))
    expect(change.undo()).toBeUndefined()
    expect(view(work).at(11)).toBeCloseTo(before.at(11))
    work.run('setChartStyle', align)
    work.run('setChartData', { data: data(91) })
    const updated = view(work.again())
    expect(updated.at(73)).toBeCloseTo(updated.at(91))
  }
})

it('H09 preserves label positions in Office and exposes the cluster preference after rotation [cap:TC03]', () => {
  const work = chartIn.deck({ kind: 'column', data: data(11) })
  work.run('setChartText', { labels })
  work.run('setChartStyle', align)
  work.run('setChartStyle', align)
  work.run('setSeries', { series: 'all', kind: 'bar' })
  const note = 'Outside labels align by cluster · Office positions them individually'
  expect(work.again().says().notes).toContain(note)
  expect(writeXml(work.again().files().xml, false)).toContain('<c:dLblPos val="outEnd"')
  const stripped = work.altered(inXml((s) => s.replace(/<ao:memory\b.*?<\/ao:memory>/s, '')))
  expect(stripped.says().notes).not.toContain(note)
  expect(stripped.says().rows).toEqual(work.says().rows)
  work.run('setChartStyle', { alignClusterLabels: false })
  expect(work.again().says().notes).not.toContain(note)
})

it('H07 keeps inside label positions and refuses alignment without a comparison group [cap:TC03]', async () => {
  const work = chartIn.deck()
  expect(work.ask('setChartStyle', { alignClusterLabels: 'yes' })).toHaveProperty('refused', 'invalid')
  for (const kind of ['line', 'stacked_bar', 'percent_column']) expect(chartIn.deck({ kind }).ask('setChartStyle', align)).toHaveProperty('refused', 'not_that_kind')
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  work.run('setChartText', { labels: { ...labels, place: 'inside_end' } })
  const picture = () => seenIn(drawChart(work.chart(), frame, fonts, plainTheme()).instructions).texts
  const before = picture()
  work.run('setChartStyle', align)
  expect(picture()).toEqual(before)
})
