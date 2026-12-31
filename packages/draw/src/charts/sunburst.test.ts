import { Result } from 'effect'
import { readAs, isRefusal } from '@office/core'
import { attribute, child, childrenOf, textOf, type Element } from '@office/ooxml'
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
const goods = {
  labels: ['Shoes', 'Hats', 'Phones', 'Laptops'],
  outerLabels: [['Clothes', 'Clothes', 'Tech', 'Tech']],
  series: [{ name: 'Sales', values: [30, 10, 20, 40] }],
}
function added(data: unknown = goods): { readonly shelf: ChartShelf; readonly refused: string | undefined } {
  const shelf = new ChartShelf('deck'),
    input = readAs(addChart.input, { on: 'page', kind: 'sunburst', title: 'What we sell', data })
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
    slices: new Map(targets.map((t) => [t.point, { ...t.sector, radius: t.radius }])),
    texts: flat(instructions).flatMap((i) => (i.kind === 'glyphs' ? [i.text] : [])),
  }
}

describe('sunburst charts', () => {
  it('H14 makes the sunburst of Office 2016 with every level of its labels, and reads it back [cap:SH-55]', () => {
    const { shelf, refused } = added(),
      files = filesOf(shelf),
      data = child(child(files.xml, 'cx:chartData'), 'cx:data'),
      levels = childrenOf(child(data, 'cx:strDim'), 'cx:lvl').map((l) => childrenOf(l, 'cx:pt').map(textOf))
    expect(refused).toBeUndefined()
    expect(files.xml.name).toBe('cx:chartSpace')
    expect(attribute(seriesIn(files.xml), 'layoutId')).toBe('sunburst')
    expect(levels).toEqual([goods.labels, goods.outerLabels[0]])
    expect(textOf(child(child(data, 'cx:strDim'), 'cx:f'))).toBe('Sheet1!$A$2:$B$5')
    expect(attribute(child(data, 'cx:numDim'), 'type')).toBe('size')
    expect(child(child(files.xml, 'cx:chart'), 'cx:plotArea')?.children).toHaveLength(1)
    expect(faultsIn(files, true)).toEqual([])
    expect(chartSays(opened(files.xml))).toMatchObject({
      kind: 'sunburst',
      rows: [
        ['Clothes Shoes', '30'],
        ['Clothes Hats', '10'],
        ['Tech Phones', '20'],
        ['Tech Laptops', '40'],
      ],
    })
  })
  it('H14 gives each row an angle as large as its number, in the ring outside its group [cap:SH-55]', () => {
    const { slices, texts } = drawn(filesOf(added().shelf).xml),
      sweeps = [1, 2, 3, 4].map((n) => slices.get(n)?.sweep ?? 0),
      [shoes, hats, phones, laptops] = [1, 2, 3, 4].map((n) => slices.get(n))
    expect(slices.size).toBe(4)
    expect(sweeps.map((s) => Math.round(s))).toEqual([108, 36, 72, 144])
    expect(laptops?.from).toBeCloseTo(0, 6)
    expect(phones?.from).toBeCloseTo(144, 6)
    expect(shoes?.from).toBeCloseTo(216, 6)
    expect(hats?.from).toBeCloseTo(324, 6)
    expect(shoes?.inner).toBeGreaterThan(0)
    for (const said of ['Clothes', 'Tech', 'Shoes', 'Laptops']) expect(texts).toContain(said)
  })
  it('H14 ends a branch early where the inner label is blank, and draws no blank number [cap:SH-55]', () => {
    const { slices } = drawn(
        filesOf(
          added({
            labels: ['Shoes', null, 'Hats'],
            outerLabels: [['Clothes', 'Services', 'Clothes']],
            series: [{ name: 'Sales', values: [30, 60, null] }],
          }).shelf,
        ).xml,
      ),
      shoes = slices.get(1),
      services = slices.get(2)
    expect([...slices.keys()].sort((a, b) => a - b)).toEqual([1, 2])
    expect(services?.sweep).toBeCloseTo(240, 6)
    expect(services?.radius).toBeCloseTo(shoes?.inner ?? 0, 6)
    expect(services?.inner).toBeGreaterThan(0)
  })
  it('H04 changes the numbers, title, colours and labels, and keeps the workbook in step [cap:SH-55]', () => {
    const { shelf } = added(),
      data = {
        labels: ['Shoes', 'Hats', 'Phones'],
        outerLabels: [['Clothes', 'Clothes', 'Tech']],
        series: [{ name: 'Sales', values: [5, 6, 7] }],
      }
    expect(run(shelf, setChartData, { data })).toBeUndefined()
    expect(
      run(shelf, setChartText, { title: 'Sold', legend: 'top', labels: { shows: ['category', 'value'] } }),
    ).toBeUndefined()
    expect(run(shelf, setChartStyle, { colours: ['#112233', '#445566'] })).toBeUndefined()
    const files = filesOf(shelf),
      fills = childrenOf(seriesIn(files.xml), 'cx:dataPt').map((p) => [
        attribute(p, 'idx'),
        attribute(child(child(child(p, 'cx:spPr'), 'a:solidFill'), 'a:srgbClr'), 'val'),
      ])
    expect(chartSays(opened(files.xml))).toMatchObject({
      title: 'Sold',
      rows: [
        ['Clothes Shoes', '5'],
        ['Clothes Hats', '6'],
        ['Tech Phones', '7'],
      ],
    })
    expect(fills).toEqual([
      ['0', '112233'],
      ['1', '112233'],
      ['2', '112233'],
      ['3', '445566'],
      ['4', '445566'],
    ])
    expect(attribute(child(child(files.xml, 'cx:chart'), 'cx:legend'), 'pos')).toBe('t')
    expect(faultsIn(files, true)).toEqual([])
    expect(run(shelf, setChartText, { title: null, labels: null, legend: null })).toBeUndefined()
    const bare = filesOf(shelf)
    expect(child(child(bare.xml, 'cx:chart'), 'cx:title')).toBeUndefined()
    expect(child(seriesIn(bare.xml), 'cx:dataLabels')).toBeUndefined()
    expect(faultsIn(bare, true)).toEqual([])
  })
  it('H04 refuses negative numbers, numbers that are all zero, axes and a second series [cap:SH-55]', () => {
    const { shelf } = added(),
      row = (values: readonly (number | null)[]): object => ({ labels: ['A', 'B'], series: [{ name: 'N', values }] })
    expect(added(row([1, -1])).refused).toContain('below zero')
    expect(added(row([0, null])).refused).toContain('above zero')
    expect(run(shelf, setChartData, { data: row([3, -2]) })).toBe('invalid')
    expect(run(shelf, setAxis, { axis: 'values', least: 0 })).toBe('not_that_kind')
    expect(run(shelf, setSeries, { series: 'Sales', axis: 'second' })).toBe('kinds_cannot_mix')
    expect(run(shelf, addSeries, { data: { series: [{ name: 'More', values: [1, 2, 3, 4] }] } })).toBe(
      'kinds_cannot_mix',
    )
  })
})
