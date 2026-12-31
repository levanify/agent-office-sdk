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
import type { Frame, Instruction } from '../model/drawing.ts'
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
    input = readAs(addChart.input, { on: 'page', kind: 'treemap', title: 'What we sell', data })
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
    targets,
    tiles: new Map(targets.map((t) => [t.point, t.frame])),
    colours: new Map(flat(instructions).flatMap((i) => (i.kind === 'glyphs' ? [[i.text, i.colour] as const] : []))),
    texts: flat(instructions).flatMap((i) => (i.kind === 'glyphs' ? [i.text] : [])),
  }
}

const area = (frames: readonly (Frame | undefined)[]): number =>
  frames.reduce((sum, f) => sum + (f?.width ?? 0) * (f?.height ?? 0), 0)
const around = (frames: readonly (Frame | undefined)[]): number => {
  const all = frames.filter((f) => f !== undefined)
  return (
    (Math.max(...all.map((f) => f.x + f.width)) - Math.min(...all.map((f) => f.x))) *
    (Math.max(...all.map((f) => f.y + f.height)) - Math.min(...all.map((f) => f.y)))
  )
}

describe('treemap charts', () => {
  it('H14 makes the treemap of Office 2016 with every level of its labels, and reads it back [cap:SH-55]', () => {
    const { shelf, refused } = added(),
      files = filesOf(shelf),
      data = child(child(files.xml, 'cx:chartData'), 'cx:data'),
      levels = childrenOf(child(data, 'cx:strDim'), 'cx:lvl').map((l) => childrenOf(l, 'cx:pt').map(textOf))
    expect(refused).toBeUndefined()
    expect(files.xml.name).toBe('cx:chartSpace')
    expect(attribute(seriesIn(files.xml), 'layoutId')).toBe('treemap')
    expect(levels).toEqual([goods.labels, goods.outerLabels[0]])
    expect(textOf(child(child(data, 'cx:strDim'), 'cx:f'))).toBe('Sheet1!$A$2:$B$5')
    expect(attribute(child(data, 'cx:numDim'), 'type')).toBe('size')
    expect(child(child(files.xml, 'cx:chart'), 'cx:plotArea')?.children).toHaveLength(1)
    expect(faultsIn(files, true)).toEqual([])
    expect(chartSays(opened(files.xml))).toMatchObject({
      kind: 'treemap',
      rows: [
        ['Clothes Shoes', '30'],
        ['Clothes Hats', '10'],
        ['Tech Phones', '20'],
        ['Tech Laptops', '40'],
      ],
    })
  })
  it('H14 gives each row an area as large as its number, inside the area of its group [cap:SH-55]', () => {
    const { tiles, texts } = drawn(filesOf(added().shelf).xml),
      all = [1, 2, 3, 4].map((n) => tiles.get(n)),
      whole = area(all)
    expect(tiles.size).toBe(4)
    expect(all.map((f) => Math.round((area([f]) / whole) * 1_000) / 10)).toEqual([30, 10, 20, 40])
    expect(around(all)).toBeCloseTo(whole, 3)
    expect(around([tiles.get(1), tiles.get(2)])).toBeCloseTo(whole * 0.4, 3)
    expect(around([tiles.get(3), tiles.get(4)])).toBeCloseTo(whole * 0.6, 3)
    for (const said of ['Clothes', 'Tech', 'Shoes', 'Laptops']) expect(texts).toContain(said)
  })
  it('H14 writes the name of a group in a colour that can be read on it, as the names of its rows [cap:SH-55]', () => {
    const { colours } = drawn(filesOf(added().shelf).xml)
    expect(colours.get('Shoes')).not.toBe(colours.get('Phones'))
    expect(colours.get('Clothes')).toBe(colours.get('Shoes'))
    expect(colours.get('Tech')).toBe(colours.get('Phones'))
  })
  it('H14 keeps the names in a treemap readable after its colours change [cap:SH-55]', () => {
    const { shelf } = added()
    expect(run(shelf, setChartStyle, { colours: ['#176B87', '#F6E9C8'] })).toBeUndefined()
    const { colours } = drawn(filesOf(shelf).xml)
    expect([colours.get('Shoes'), colours.get('Clothes')]).toEqual(['#FFFFFF', '#FFFFFF'])
    expect([colours.get('Phones'), colours.get('Tech')]).toEqual(['#000000', '#000000'])
  })
  it('H14 leaves out a label that does not fit, and draws blanks as nothing, always the same [cap:SH-55]', () => {
    const xml = filesOf(
        added({ labels: ['Large', 'Tiny', 'Blank'], series: [{ name: 'N', values: [5_000, 1, null] }] }).shelf,
      ).xml,
      { tiles, texts } = drawn(xml)
    expect([...tiles.keys()].sort((a, b) => a - b)).toEqual([1, 2])
    expect(texts).toContain('Large')
    expect(texts).not.toContain('Tiny')
    expect(texts).not.toContain('Blank')
    expect(drawn(xml)).toMatchObject({ targets: drawn(xml).targets, tiles, texts })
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
