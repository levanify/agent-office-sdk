import { Result } from 'effect'
import { readAs, isRefusal } from '@office/core'
import { attribute, child, childrenOf, element, textOf, withChildren, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { addSeries } from '../edits/chart/add-series.ts'
import { setAxis } from '../edits/chart/set-axis.ts'
import { setChartData } from '../edits/chart/set-chart-data.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { faultsIn } from './chart-faults.ts'
import { openChart, type ChartFiles } from './chart-files.ts'
import { chartSays } from './chart-says.ts'
import type { Chart } from './chart.ts'
import { drawChart } from './draw-chart.ts'
import { plainTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)))
})
interface Preparing {
  readonly prepare: typeof setSeries.prepare
}
const steps = { labels: ['Leads', 'Calls', 'Deals'], series: [{ name: 'People', values: [200, 100, 50] }] }
function added(data: unknown = steps): { readonly shelf: ChartShelf; readonly refused: string | undefined } {
  const shelf = new ChartShelf('deck'),
    input = readAs(addChart.input, { on: 'page', kind: 'funnel', title: 'From lead to deal', data })
  expect(Result.isSuccess(input)).toBe(true)
  const ready = addChart.prepare(
    shelf,
    Result.getOrUndefined(input) ?? { on: 'page', kind: 'line', data: {} },
    shelfContext(),
  )
  if (isRefusal(ready)) return { shelf, refused: ready.message }
  ready.run(shelf)
  return { shelf, refused: undefined }
}
const filesOf = (shelf: ChartShelf): ChartFiles => {
  const files = shelf.charts.files(shelf.names[0] ?? '')
  if (files === undefined) throw new Error('The chart is missing')
  return files
}
const seriesIn = (xml: Element): Element | undefined =>
  child(child(child(child(xml, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion'), 'cx:series')
function opened(xml: Element): Chart {
  const read = openChart({ xml })
  if (read.kind === 'kept') throw new Error(read.why)
  return read.chart
}
function run(shelf: ChartShelf, edit: Preparing, input: object): string | undefined {
  const ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
  if (isRefusal(ready)) return ready.refused
  ready.run(shelf)
  return undefined
}
const flat = (list: readonly Instruction[]): readonly Instruction[] =>
  list.flatMap((one) => (one.kind === 'clip' || one.kind === 'group' ? flat(one.inside) : [one]))
function drawn(xml: Element) {
  const { instructions, targets } = drawChart(opened(xml), { x: 0, y: 0, width: 480, height: 300 }, fonts, plainTheme())
  return {
    bars: targets.map((t) => t.frame),
    texts: flat(instructions).flatMap((i) => (i.kind === 'glyphs' ? [i.text] : [])),
  }
}

describe('funnel charts', () => {
  it('H14 makes the funnel of Office 2016, reads it back and finds no fault in it [cap:SH-55]', () => {
    const { shelf, refused } = added(),
      files = filesOf(shelf),
      data = child(child(files.xml, 'cx:chartData'), 'cx:data')
    expect(refused).toBeUndefined()
    expect(files.xml.name).toBe('cx:chartSpace')
    expect(attribute(seriesIn(files.xml), 'layoutId')).toBe('funnel')
    expect(textOf(child(child(data, 'cx:strDim'), 'cx:f'))).toBe('Sheet1!$A$2:$A$4')
    expect(attribute(child(data, 'cx:numDim'), 'type')).toBe('val')
    expect(textOf(child(child(data, 'cx:numDim'), 'cx:f'))).toBe('Sheet1!$B$2:$B$4')
    expect(files.workbook?.length).toBeGreaterThan(1_000)
    expect(faultsIn(files, true)).toEqual([])
    expect(chartSays(opened(files.xml))).toMatchObject({
      kind: 'funnel',
      title: 'From lead to deal',
      rows: [
        ['Leads', '200'],
        ['Calls', '100'],
        ['Deals', '50'],
      ],
    })
  })
  it('H14 draws a centred bar for each row in the given order, as wide as its number [cap:SH-55]', () => {
    const { shelf } = added(),
      { bars, texts } = drawn(filesOf(shelf).xml),
      [leads, calls, deals] = bars
    expect(bars).toHaveLength(3)
    expect((calls?.width ?? 0) / (leads?.width ?? 1)).toBeCloseTo(0.5, 3)
    expect((deals?.width ?? 0) / (leads?.width ?? 1)).toBeCloseTo(0.25, 3)
    for (const bar of bars) expect(bar.x + bar.width / 2).toBeCloseTo((leads?.x ?? 0) + (leads?.width ?? 0) / 2, 3)
    expect((leads?.y ?? 0) < (calls?.y ?? 0) && (calls?.y ?? 0) < (deals?.y ?? 0)).toBe(true)
    for (const said of ['Leads', 'Calls', 'Deals', '200', '50']) expect(texts).toContain(said)
  })
  it('H04 changes the numbers, title, colours and labels, and keeps the workbook in step [cap:SH-55]', () => {
    const { shelf } = added()
    expect(
      run(shelf, setChartData, {
        data: { labels: ['Leads', 'Deals'], series: [{ name: 'People', values: [90, 30] }] },
      }),
    ).toBeUndefined()
    expect(run(shelf, setChartText, { title: 'Fewer steps', labels: { shows: ['category', 'value'] } })).toBeUndefined()
    expect(run(shelf, setChartStyle, { colours: ['#112233'] })).toBeUndefined()
    expect(run(shelf, setSeries, { series: 'People', points: [{ point: 'Deals', colour: '#445566' }] })).toBeUndefined()
    const files = filesOf(shelf),
      series = seriesIn(files.xml)
    expect(chartSays(opened(files.xml))).toMatchObject({
      title: 'Fewer steps',
      rows: [
        ['Leads', '90'],
        ['Deals', '30'],
      ],
    })
    expect(attribute(child(child(child(series, 'cx:spPr'), 'a:solidFill'), 'a:srgbClr'), 'val')).toBe('112233')
    expect(childrenOf(series, 'cx:dataPt').map((p) => attribute(p, 'idx'))).toEqual(['1'])
    expect(attribute(child(child(series, 'cx:dataLabels'), 'cx:visibility'), 'categoryName')).toBe('1')
    expect(faultsIn(files, true)).toEqual([])
  })
  it('H12 keeps what Office wrote and we do not know, through a change of the numbers [cap:SH-55]', () => {
    const { shelf } = added(),
      name = shelf.names[0] ?? '',
      foreign = element('cx:extLst', {}, [
        element('cx:ext', { uri: '{11111111-2222-4333-8444-555555555555}' }, [element('cx:fmtOvrs')]),
      ]),
      grown = (e: Element): Element =>
        e.name === 'cx:series'
          ? withChildren(e, [...e.children, foreign])
          : withChildren(
              e,
              e.children.map((c) => (typeof c === 'string' ? c : grown(c))),
            ),
      files = filesOf(shelf)
    shelf.charts.put(name, { ...files, xml: grown(files.xml) })
    expect(
      run(shelf, setChartData, { data: { labels: ['Leads'], series: [{ name: 'People', values: [7] }] } }),
    ).toBeUndefined()
    expect(child(seriesIn(filesOf(shelf).xml), 'cx:extLst')).toEqual(foreign)
  })
  it('H04 refuses what a funnel cannot have, and numbers it cannot show [cap:SH-55]', () => {
    const { shelf } = added(),
      with_ = (values: readonly (number | null)[]): object => ({ labels: ['A', 'B'], series: [{ name: 'N', values }] })
    expect(added(with_([1, -1])).refused).toContain('below zero')
    expect(added(with_([0, null])).refused).toContain('above zero')
    expect(added({ labels: ['A'], series: [{ values: [1] }, { values: [2] }] }).refused).toContain('one series')
    expect(run(shelf, setAxis, { axis: 'values', least: 0 })).toBe('not_that_kind')
    expect(run(shelf, setSeries, { series: 'People', axis: 'second' })).toBe('kinds_cannot_mix')
    expect(run(shelf, setSeries, { series: 'People', fit: 'linear' })).toBe('invalid')
    expect(run(shelf, addSeries, { data: { series: [{ name: 'More', values: [1, 2, 3] }] } })).toBe('kinds_cannot_mix')
    expect(run(shelf, setChartStyle, { hole: 20 })).toBe('not_that_kind')
    expect(run(shelf, setChartStyle, { gridlines: 'quiet' })).toBe('not_that_kind')
  })
  it('H04 turns columns into a funnel and back with the same numbers [cap:SH-55]', () => {
    const { shelf } = added(),
      before = chartSays(opened(filesOf(shelf).xml)).rows
    expect(run(shelf, setSeries, { series: 'all', kind: 'column' })).toBeUndefined()
    expect(chartSays(opened(filesOf(shelf).xml))).toMatchObject({ kind: 'column', rows: before })
    expect(run(shelf, setSeries, { series: 'all', kind: 'funnel' })).toBeUndefined()
    expect(chartSays(opened(filesOf(shelf).xml))).toMatchObject({ kind: 'funnel', rows: before })
    expect(faultsIn(filesOf(shelf), true)).toEqual([])
  })
})
