import { Result } from 'effect'
import { readAs, isRefusal } from '@office/core'
import { attribute, child, childrenOf, element, writeXml, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { addSeries } from '../edits/chart/add-series.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { openChart } from './chart-files.ts'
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
const scores = {
  labels: ['Speed', 'Price', 'Range', 'Comfort'],
  series: [
    { name: 'Ours', values: [10, 5, 10, 5] },
    { name: 'Theirs', values: [4, 8, 6, 2] },
  ],
}
function made(kind: string, data: unknown = scores): ChartShelf {
  const shelf = new ChartShelf('deck'),
    input = readAs(addChart.input, { on: 'page', kind, data })
  expect(Result.isSuccess(input)).toBe(true)
  const ready = addChart.prepare(
    shelf,
    Result.getOrUndefined(input) ?? { on: 'page', kind: 'line', data: {} },
    shelfContext(),
  )
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  return shelf
}
const xmlOf = (shelf: ChartShelf): Element => {
  const files = shelf.charts.files(shelf.names[0] ?? '')
  if (files === undefined) throw new Error('The chart is missing')
  return files.xml
}
const plotArea = (xml: Element): Element | undefined => child(child(xml, 'c:chart'), 'c:plotArea')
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
interface Corner {
  readonly x: number
  readonly y: number
}
const corners = (path: string): readonly Corner[] =>
  [...path.matchAll(/[ML](-?[\d.]+) (-?[\d.]+)/g)].map(([, x, y]) => ({ x: Number(x), y: Number(y) }))
function drawn(xml: Element) {
  const { instructions, notExact, targets } = drawChart(
      opened(xml),
      { x: 0, y: 0, width: 480, height: 360 },
      fonts,
      plainTheme(),
    ),
    all = flat(instructions)
  return {
    notExact,
    targets,
    texts: all.flatMap((one) => (one.kind === 'glyphs' ? [one.text] : [])),
    lines: all.flatMap((one) => (one.kind === 'path' && (one.stroke?.width ?? 0) > 2 ? [one.path] : [])),
    fills: all.flatMap((one) =>
      one.kind === 'path' && one.fill !== undefined && corners(one.path).length === 4 && one.path.endsWith('Z')
        ? [one.path]
        : [],
    ),
  }
}
const far = (a: Corner | undefined, b: Corner | undefined): number =>
  Math.hypot((a?.x ?? 0) - (b?.x ?? 0), (a?.y ?? 0) - (b?.y ?? 0))

describe('radar charts', () => {
  it.each([
    ['radar', 'marker'],
    ['filled_radar', 'filled'],
  ])(
    'H14 makes a %s chart that Office knows, and reads it back as one that can be changed [cap:SH-55]',
    (kind, style) => {
      const xml = xmlOf(made(kind)),
        group = child(plotArea(xml), 'c:radarChart')
      expect(attribute(child(group, 'c:radarStyle'), 'val')).toBe(style)
      expect(child(group, 'c:grouping')).toBeUndefined()
      expect(childrenOf(group, 'c:ser')).toHaveLength(2)
      expect(childrenOf(group, 'c:axId')).toHaveLength(2)
      expect(chartSays(opened(xml)).kind).toBe(kind.replace('_', ' '))
    },
  )
  it('H14 puts each label on its own spoke, and each number as far out as it is large [cap:SH-55]', () => {
    const { lines, texts, notExact, targets } = drawn(xmlOf(made('radar'))),
      [top, right, bottom, left] = corners(lines[0] ?? ''),
      centre = { x: top?.x ?? 0, y: right?.y ?? 0 }
    expect(notExact).toEqual([])
    expect(lines[0]?.endsWith('Z')).toBe(true)
    expect(bottom?.x).toBeCloseTo(centre.x, 3)
    expect(left?.y).toBeCloseTo(centre.y, 3)
    expect(top?.y).toBeLessThan(centre.y)
    expect(right?.x).toBeGreaterThan(centre.x)
    expect(far(top, centre)).toBeCloseTo(far(bottom, centre), 3)
    expect(far(right, centre) / far(top, centre)).toBeCloseTo(0.5, 3)
    for (const label of scores.labels) expect(texts).toContain(label)
    expect(targets).toHaveLength(8)
  })
  it('H14 fills the shape of every series of a filled radar chart [cap:SH-55]', () => {
    expect(drawn(xmlOf(made('filled_radar'))).fills).toHaveLength(2)
  })
  it('H01 opens the line of a radar chart where a number is missing [cap:SH-55]', () => {
    const { lines } = drawn(
      xmlOf(made('radar', { labels: scores.labels, series: [{ name: 'Ours', values: [10, null, 10, 5] }] })),
    )
    expect(lines).toHaveLength(1)
    expect(lines[0]?.endsWith('Z')).toBe(false)
    expect(corners(lines[0] ?? '').length).toBe(3)
  })
  it('H04 keeps the style of a radar chart from Office through a change of its numbers [cap:SH-55]', () => {
    const plain = (e: Element): Element =>
        e.name === 'c:radarStyle'
          ? element('c:radarStyle', { val: 'standard' })
          : { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : plain(c))) },
      shelf = made('radar'),
      name = shelf.names[0] ?? '',
      files = shelf.charts.files(name)
    if (files === undefined) throw new Error('The chart is missing')
    const read = opened(plain(files.xml))
    expect(writeXml(plain(files.xml), false)).toContain('<c:radarStyle val="standard"/>')
    expect(chartSays(read).kind).toBe('radar')
    expect(drawn(plain(files.xml)).notExact).toEqual([])
  })
  it('H04 turns columns into a radar chart and back with the same numbers [cap:SH-55]', () => {
    const shelf = made('column'),
      before = chartSays(opened(xmlOf(shelf))).rows
    expect(run(shelf, setSeries, { series: 'all', kind: 'radar' })).toBeUndefined()
    expect(chartSays(opened(xmlOf(shelf)))).toMatchObject({ kind: 'radar', rows: before })
    expect(run(shelf, setSeries, { series: 'all', kind: 'filled_radar' })).toBeUndefined()
    expect(chartSays(opened(xmlOf(shelf)))).toMatchObject({ kind: 'filled radar', rows: before })
    expect(run(shelf, setSeries, { series: 'all', kind: 'column' })).toBeUndefined()
    expect(chartSays(opened(xmlOf(shelf)))).toMatchObject({ kind: 'column', rows: before })
    expect(child(plotArea(xmlOf(shelf)), 'c:radarChart')).toBeUndefined()
  })
  it('H04 adds a series to a radar chart, and refuses to mix it with another kind or axis [cap:SH-55]', () => {
    const shelf = made('radar'),
      more = { data: { name: 'Third', values: [1, 2, 3, 4] } }
    expect(run(shelf, setSeries, { series: 'Ours', kind: 'line' })).toBe('kinds_cannot_mix')
    expect(run(shelf, setSeries, { series: 'Ours', axis: 'second' })).toBe('kinds_cannot_mix')
    expect(childrenOf(child(plotArea(xmlOf(shelf)), 'c:radarChart'), 'c:ser')).toHaveLength(2)
    expect(Result.isSuccess(readAs(addSeries.input, { chart: shelf.names[0], ...more, kind: 'radar' }))).toBe(false)
  })
})
