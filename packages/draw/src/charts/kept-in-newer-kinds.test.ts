import { Schema } from 'effect'
import { isRefusal } from '@office/core'
import {
  attribute,
  child,
  element,
  everyElement,
  mapElements,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import { openChart, type ChartFiles } from './chart-files.ts'
import { chartSays } from './chart-says.ts'
import type { Chart } from './chart.ts'
import { drawChart } from './draw-chart.ts'
import { stockColoursIn } from './stock.ts'
import { plainTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)))
})
const goods = { labels: ['Shoes', 'Hats', 'Phones'], series: [{ name: 'Sales', values: [30, 10, 20] }] }
const prices = {
  labels: ['Mon', 'Tue'],
  series: [
    { name: 'Open', values: [10, 14] },
    { name: 'High', values: [16, 15] },
    { name: 'Low', values: [9, 8] },
    { name: 'Close', values: [14, 9] },
  ],
}
function added(kind: string, data: object = goods): ChartShelf {
  const shelf = new ChartShelf('deck'),
    ready = addChart.prepare(
      shelf,
      Schema.decodeUnknownSync(addChart.input)({ on: 'page', kind, data }),
      shelfContext(),
    )
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  return shelf
}
const filesOf = (shelf: ChartShelf): ChartFiles => {
  const files = shelf.charts.files(shelf.names[0] ?? '')
  if (files === undefined) throw new Error('The chart is missing')
  return files
}
function opened(xml: Element): Chart {
  const read = openChart({ xml })
  if (read.kind === 'kept') throw new Error(read.why)
  return read.chart
}
interface Preparing {
  readonly prepare: typeof setSeries.prepare
}
function run(shelf: ChartShelf, edit: Preparing, input: object): string | undefined {
  const ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
  if (isRefusal(ready)) return ready.refused
  ready.run(shelf)
  return undefined
}
const named = (xml: Element, name: string): Element | undefined => [...everyElement(xml)].find((e) => e.name === name)
const altered = (shelf: ChartShelf, change: (e: Element) => Element): void => {
  const files = filesOf(shelf)
  shelf.charts.put(shelf.names[0] ?? '', { ...files, xml: mapElements(files.xml, change) })
}

describe('what stays when one thing of a newer kind changes', () => {
  it('H14 leaves unfilled rising bars unfilled when only the falling colour changes [cap:SH-55]', () => {
    const shelf = added('candlestick', prices),
      unfilled = element('c:spPr', {}, [element('a:noFill')])
    altered(shelf, (e) => (e.name === 'c:upBars' ? withChildren(e, [unfilled]) : e))
    const now = stockColoursIn(opened(filesOf(shelf).xml).spec)?.map((c) => c.colour) ?? []
    expect(run(shelf, setChartStyle, { colours: [now[0], '#aa0000'] })).toBeUndefined()
    const { xml } = filesOf(shelf)
    expect(child(child(named(xml, 'c:upBars'), 'c:spPr'), 'a:noFill')).toBeDefined()
    expect(JSON.stringify(named(xml, 'c:downBars')).toLowerCase()).toContain('aa0000')
  })
  it('H14 fills unfilled bars with the very colour that was reported for them, when that is asked for [cap:SH-55]', () => {
    const shelf = added('candlestick', prices),
      unfilled = element('c:spPr', {}, [element('a:noFill')])
    altered(shelf, (e) => (e.name === 'c:upBars' ? withChildren(e, [unfilled]) : e))
    const [rising] = stockColoursIn(opened(filesOf(shelf).xml).spec) ?? []
    expect(run(shelf, setChartStyle, { colours: [rising?.colour] })).toBeUndefined()
    const { xml } = filesOf(shelf)
    expect(child(child(named(xml, 'c:upBars'), 'c:spPr'), 'a:solidFill')).toBeDefined()
  })
  it('H14 keeps the transparency of falling bars when only the rising colour changes [cap:SH-55]', () => {
    const shelf = added('candlestick', prices),
      clear = element('c:spPr', {}, [
        element('a:solidFill', {}, [element('a:srgbClr', { val: '112233' }, [element('a:alpha', { val: 50_000 })])]),
      ])
    altered(shelf, (e) => (e.name === 'c:downBars' ? withChildren(e, [clear]) : e))
    const now = stockColoursIn(opened(filesOf(shelf).xml).spec)?.map((c) => c.colour) ?? []
    expect(run(shelf, setChartStyle, { colours: ['#00aa00', now[1]] })).toBeUndefined()
    expect(named(filesOf(shelf).xml, 'a:alpha')).toBeDefined()
  })
  it.each(['radar', 'treemap'])(
    'H04 says that a %s chart has no table of its data before the table goes [cap:SH-55]',
    (kind) => {
      const shelf = added('column')
      expect(run(shelf, setChartText, { table: true })).toBeUndefined()
      expect(run(shelf, setSeries, { series: 'all', kind })).toBe('would_lose')
      expect(run(shelf, setSeries, { series: 'all', kind, mayLose: true })).toBeUndefined()
      expect(chartSays(opened(filesOf(shelf).xml)).kind).toBe(kind)
    },
  )
  it('H12 opens a filled radar whose series carry a marker, and keeps the marker [cap:SH-55]', () => {
    const shelf = added('filled_radar')
    altered(shelf, (e) => {
      if (e.name !== 'c:ser') return e
      const at = e.children.findIndex((c) => typeof c !== 'string' && c.name === 'c:cat')
      return withChildren(e, [
        ...e.children.slice(0, at),
        element('c:marker', {}, [element('c:symbol', { val: 'none' })]),
        ...e.children.slice(at),
      ])
    })
    expect(openChart(filesOf(shelf)).kind).toBe('editable')
    expect(run(shelf, setChartText, { title: 'Goods' })).toBeUndefined()
    expect(named(filesOf(shelf).xml, 'c:marker')).toBeDefined()
  })
  it('H12 keeps where Office aligned the legend of a treemap [cap:SH-55]', () => {
    const shelf = added('treemap')
    expect(run(shelf, setChartText, { legend: 'top' })).toBeUndefined()
    altered(shelf, (e) => (e.name === 'cx:legend' ? withAttributes(e, { align: 'min' }) : e))
    expect(run(shelf, setChartText, { title: 'Goods' })).toBeUndefined()
    expect(attribute(named(filesOf(shelf).xml, 'cx:legend'), 'align')).toBe('min')
  })
})

describe('newer charts with many rows', () => {
  it.each(['funnel', 'treemap', 'sunburst'])(
    'H14 takes about as long per row for a %s of 8,000 rows as for one of 2,000 [cap:SH-55]',
    (kind) => {
      const timeOf = (rows: number): number => {
        const count = Array.from({ length: rows }, (_, i) => i),
          shelf = added(kind, { labels: count.map((i) => `Row ${i}`), series: [{ values: count.map((i) => i + 1) }] })
        if (kind !== 'funnel') expect(run(shelf, setChartText, { legend: 'right' })).toBeUndefined()
        const chart = opened(filesOf(shelf).xml),
          start = performance.now()
        drawChart(chart, { x: 0, y: 0, width: 480, height: 300 }, fonts, plainTheme())
        return performance.now() - start
      }
      timeOf(200)
      expect(timeOf(8_000)).toBeLessThan(Math.max(400, 9 * timeOf(2_000)))
    },
    120_000,
  )
})
