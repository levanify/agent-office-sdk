import { isRefusal } from '@office/core'
import { attribute, child, childrenOf, writeXml, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { addSeries } from '../edits/chart/add-series.ts'
import { moveSeries } from '../edits/chart/move-series.ts'
import { putChartBack } from '../edits/chart/put-chart-back.ts'
import { removeSeries } from '../edits/chart/remove-series.ts'
import { setAxis } from '../edits/chart/set-axis.ts'
import { setChartData } from '../edits/chart/set-chart-data.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { openChart } from './chart-files.ts'
import { chartSays } from './chart-says.ts'
import { linesOf, type Chart } from './chart.ts'
import { drawChart } from './draw-chart.ts'
import { plainTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)))
})
interface Preparing {
  readonly prepare: typeof setSeries.prepare
}
const dial = (...values: readonly (number | null)[]) => ({
  labels: ['Score', ...(values.length > 3 ? ['Poor', 'Fair', 'Good'] : ['Least']), 'Most'],
  series: [{ name: 'Score', values: [...values] }],
})
const banded = (value: number | null) => dial(value, 0, 50, 80, 100)
function asked(data: unknown) {
  const shelf = new ChartShelf('deck'),
    input = addChart.input.safeParse({ on: 'page', kind: 'gauge', data, title: 'Customer score' })
  expect(input.success).toBe(true)
  return {
    shelf,
    ready: addChart.prepare(shelf, input.data ?? { on: 'page', kind: 'line', data: {} }, shelfContext()),
  }
}
function made(data: unknown): ChartShelf {
  const { shelf, ready } = asked(data)
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  return shelf
}
const filesOf = (shelf: ChartShelf) => {
  const files = shelf.charts.files(shelf.names[0] ?? '')
  if (files === undefined) throw new Error('The chart is missing')
  return files
}
function opened(xml: Element): Chart {
  const read = openChart({ xml })
  if (read.kind === 'kept') throw new Error(read.why)
  return read.chart
}
const chartOf = (shelf: ChartShelf): Chart => opened(filesOf(shelf).xml)
const ringIn = (xml: Element): Element | undefined =>
  child(child(child(xml, 'c:chart'), 'c:plotArea'), 'c:doughnutChart')
function run(shelf: ChartShelf, edit: Preparing, input: object): string | undefined {
  const ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
  if (isRefusal(ready)) return ready.refused
  ready.run(shelf)
  return undefined
}
const flat = (list: readonly Instruction[]): readonly Instruction[] =>
  list.flatMap((one) => (one.kind === 'clip' || one.kind === 'group' ? flat(one.inside) : [one]))
function drawn(chart: Chart) {
  const { instructions, notExact, targets } = drawChart(
      chart,
      { x: 0, y: 0, width: 480, height: 360 },
      fonts,
      plainTheme(),
    ),
    all = flat(instructions),
    names = new Map(linesOf(chart.spec).map((line) => [line.number, line.name?.text ?? '']))
  return {
    notExact,
    painted: all.flatMap((one) => (one.kind === 'path' && one.fill !== undefined ? [one.fill] : [])),
    texts: all.flatMap((one) => (one.kind === 'glyphs' ? [one.text] : [])),
    sectors: targets.map((t) => ({
      part: names.get(t.seriesId) ?? '',
      point: t.point,
      from: Math.round((t.sector?.from ?? 0) * 100) / 100,
      sweep: Math.round((t.sector?.sweep ?? 0) * 100) / 100,
    })),
  }
}
const sweepOf = (chart: Chart, part: string): readonly number[] =>
  drawn(chart).sectors.flatMap((s) => (s.part === part ? [s.sweep] : []))

describe('gauges', () => {
  it('H14 makes a gauge as a ring that Office can edit, with half of each part left empty, and reads it back as a gauge [cap:SH-55]', () => {
    const { xml } = filesOf(made(banded(72))),
      ring = ringIn(xml)
    expect(attribute(child(ring, 'c:firstSliceAng'), 'val')).toBe('270')
    expect(childrenOf(ring, 'c:ser')).toHaveLength(4)
    for (const line of linesOf(opened(xml).spec).slice(2)) {
      const values = line.values.values.map(Number)
      expect(values.at(-1)).toBe(values.slice(0, -1).reduce((sum, v) => sum + v, 0))
    }
    expect(chartSays(opened(xml))).toMatchObject({
      kind: 'gauge',
      columns: ['Label', 'Value'],
      rows: [
        ['Score', '72'],
        ['Poor', '0'],
        ['Fair', '50'],
        ['Good', '80'],
        ['Most', '100'],
      ],
    })
  })
  it.each([
    ['the minimum', 20, []],
    ['the middle', 70, [90]],
    ['the maximum', 120, [180]],
    ['below the minimum', -35, []],
    ['above the maximum', 145, [180]],
  ])('H14 puts the indicator at %s and writes the true value and both limits [cap:SH-55]', (_, value, sweep) => {
    const chart = chartOf(made(dial(value, 20, 120))),
      { texts, notExact } = drawn(chart)
    expect(notExact).toEqual([])
    expect(sweepOf(chart, 'Value')).toEqual(sweep)
    for (const text of [value, 20, 120]) expect(texts).toContain(String(text))
    expect(chartSays(chart).notes.some((note) => note.includes('indicator stops'))).toBe(value < 20 || value > 120)
  })
  it('H14 draws each band at its own share of the upper half, and nothing below it [cap:SH-55]', () => {
    const { sectors, texts, painted } = drawn(chartOf(made(banded(72))))
    expect(sectors.filter((s) => s.part === 'Bands')).toEqual([
      { part: 'Bands', point: 2, from: 270, sweep: 90 },
      { part: 'Bands', point: 3, from: 360, sweep: 54 },
      { part: 'Bands', point: 4, from: 414, sweep: 36 },
    ])
    expect(new Set(sectors.map((s) => s.part))).toEqual(new Set(['Bands', 'Value']))
    for (const s of sectors) expect(s.from + s.sweep).toBeLessThanOrEqual(450)
    expect(painted).toHaveLength(8)
    for (const name of ['Poor', 'Fair', 'Good']) expect(texts).toContain(name)
    for (const name of ['Score', 'Most']) expect(texts).not.toContain(name)
  })
  it('H01 says that a value is missing and draws no indicator for it [cap:SH-55]', () => {
    const chart = chartOf(made(dial(null, 0, 100)))
    expect(sweepOf(chart, 'Value')).toEqual([])
    expect(chartSays(chart).rows[0]).toEqual(['Score', 'missing'])
  })
  it.each([
    ['equal limits', dial(5, 10, 10), 'bad_limits'],
    ['limits the wrong way round', dial(5, 10, 0), 'bad_limits'],
    ['bands out of order', dial(5, 0, 80, 50, 100), 'bad_limits'],
    ['a missing limit', dial(5, 0, null), 'bad_limits'],
    ['no maximum', { labels: ['Score', 'Least'], series: [{ name: 'Score', values: [5, 0] }] }, 'needs_data'],
  ])('H01 refuses %s in words that say what to give [cap:SH-55]', (_, data, reason) => {
    const { ready } = asked(data)
    expect(isRefusal(ready) ? ready.refused : 'made').toBe(reason)
    expect(isRefusal(ready) ? ready.message : '').toMatch(/minimum/)
  })
  it('H01 says so when it was given more than the one series it can show [cap:SH-55]', () => {
    const { labels, series } = dial(40, 0, 100),
      shelf = made({ labels, series: [...series, { name: 'Last year', values: [30, 0, 100] }] })
    expect(chartSays(chartOf(shelf)).notes).toEqual(['A gauge shows one series. 1 more was left out'])
    expect(run(shelf, setChartData, { data: dial(45, 0, 100) })).toBeUndefined()
    expect(chartSays(chartOf(shelf)).notes).toEqual([])
  })
  it('H04 moves the indicator with a new value, keeps the colours, and can be undone [cap:SH-55]', () => {
    const shelf = made(banded(25)),
      colours = ['#112233', '#AA0000', '#BB8800', '#008800']
    expect(run(shelf, setChartStyle, { colours })).toBeUndefined()
    const before = writeXml(filesOf(shelf).xml, false),
      ready = setChartData.prepare(shelf, { chart: shelf.names[0] ?? '', data: banded(75) }, shelfContext())
    if (isRefusal(ready)) throw new Error(ready.message)
    const done = ready.run(shelf)
    expect(sweepOf(chartOf(shelf), 'Value')).toEqual([135])
    const { painted } = drawn(chartOf(shelf))
    for (const colour of colours) expect(painted.map((fill) => JSON.stringify(fill)).join()).toContain(colour)
    expect(chartOf(shelf).spec.finance?.kind).toBe('gauge')
    if (isRefusal(done)) throw new Error(done.message)
    expect(writeXml(filesOf(shelf).xml, false)).not.toBe(before)
    const back = putChartBack.confirm(shelf, done.recorded)
    if (isRefusal(back)) throw new Error(back.message)
    back.run(shelf)
    expect(writeXml(filesOf(shelf).xml, false)).toBe(before)
  })
  it('H04 adds and removes bands with new data, and leaves no empty legend behind [cap:SH-55]', () => {
    const shelf = made(banded(72))
    expect(run(shelf, setChartData, { data: dial(72, 0, 100) })).toBeUndefined()
    expect(linesOf(chartOf(shelf).spec)).toHaveLength(3)
    expect(chartOf(shelf).spec.legend).toBeUndefined()
    expect(run(shelf, setChartText, { legend: 'right' })).toBe('not_that_kind')
    expect(run(shelf, setChartData, { data: banded(30) })).toBeUndefined()
    expect(sweepOf(chartOf(shelf), 'Bands')).toEqual([90, 54, 36])
    expect(run(shelf, setChartText, { legend: 'right' })).toBeUndefined()
    const { texts } = drawn(chartOf(shelf))
    for (const name of ['Poor', 'Fair', 'Good']) expect(texts).toContain(name)
    expect(texts).not.toContain('Most')
  })
  it('H04 refuses what makes no sense on a gauge and leaves the chart as it was [cap:SH-55]', () => {
    const shelf = made(banded(72)),
      before = writeXml(filesOf(shelf).xml, false)
    const wrong: readonly (readonly [Preparing, object, string])[] = [
      [setAxis, { axis: 'values', least: 0 }, 'not_that_kind'],
      [setSeries, { series: 'Value', axis: 'second' }, 'kinds_cannot_mix'],
      [setSeries, { series: 'Value', kind: 'line' }, 'kinds_cannot_mix'],
      [setSeries, { series: 'Value', fit: 'linear' }, 'not_that_kind'],
      [setSeries, { series: 'Value', labels: { shows: ['percent'] } }, 'not_that_kind'],
      [setSeries, { series: 'Value', points: [{ point: 'Most', colour: '#FF0000' }] }, 'not_that_kind'],
      [setSeries, { series: 'Limits', colour: '#FF0000' }, 'not_that_kind'],
      [setChartText, { labels: { shows: ['value'] } }, 'not_that_kind'],
      [setChartStyle, { turned: 0 }, 'not_that_kind'],
      [addSeries, { data: { series: [{ name: 'More', values: [1] }] } }, 'not_that_kind'],
      [removeSeries, { series: 'Bands' }, 'not_that_kind'],
      [moveSeries, { series: 'Bands', to: 1 }, 'not_that_kind'],
    ]
    for (const [edit, input, reason] of wrong) expect([input, run(shelf, edit, input)]).toEqual([input, reason])
    expect(writeXml(filesOf(shelf).xml, false)).toBe(before)
  })
  it('H04 turns a gauge into columns with the numbers that were given [cap:SH-55]', () => {
    const shelf = made(dial(72, 0, 100))
    expect(run(shelf, setSeries, { series: 'all', kind: 'column' })).toBeUndefined()
    expect(chartSays(chartOf(shelf))).toMatchObject({
      kind: 'column',
      rows: [
        ['Score', '72'],
        ['Least', '0'],
        ['Most', '100'],
      ],
    })
    expect(ringIn(filesOf(shelf).xml)).toBeUndefined()
  })
  it('H04 forgets the gauge when Office changed one of its parts, and still shows the ring [cap:SH-55]', () => {
    const { xml } = filesOf(made(dial(72, 0, 100))),
      changed = (e: Element): Element =>
        e.name === 'c:v' && e.children[0] === '28'
          ? { ...e, children: ['40'] }
          : { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : changed(c))) },
      read = opened(changed(xml))
    expect(read.spec.finance).toBeUndefined()
    expect(chartSays(read).kind).toBe('doughnut')
    expect(drawn(read).notExact).toEqual([])
  })
})
