import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import type { Element } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setAxis } from '../edits/chart/set-axis.ts'
import { setChartData } from '../edits/chart/set-chart-data.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { openChart } from './chart-files.ts'
import { blanksOf, stackOf } from './chart-scales.ts'
import { chartSays } from './chart-says.ts'
import type { Chart } from './chart.ts'
import { drawChart } from './draw-chart.ts'
import { plainTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url))) })
interface Edit { readonly prepare: typeof setAxis.prepare }
type Steps = readonly (readonly [Edit, object])[]
const failing = 987_654
const asError = (e: Element): Element => ({ ...e, children: e.name === 'c:v' && e.children[0] === String(failing) ? ['#N/A'] : e.children.map((c) => (typeof c === 'string' ? c : asError(c))) })
function made(kind: string, values: readonly (number | null)[], steps: Steps = [], second?: readonly (number | null)[]): Chart {
  const shelf = new ChartShelf('deck'), data = { labels: values.map((_, i) => `L${i + 1}`), series: [{ name: 'One', values }, ...second === undefined ? [] : [{ name: 'Two', values: second }]] }
  for (const [edit, input] of [[addChart, { on: 'page', kind, data }], ...steps] as const) {
    const ready = edit.prepare(shelf, shelf.names[0] === undefined ? input : { chart: shelf.names[0], ...input }, shelfContext())
    if (isRefusal(ready)) throw new Error(ready.message)
    ready.run(shelf)
  }
  const files = shelf.charts.files(shelf.names[0] ?? ''), opened = files === undefined ? undefined : openChart({ ...files, xml: asError(files.xml) })
  if (opened?.kind !== 'editable') throw new Error('The chart cannot be read')
  return opened.chart
}
interface Text { readonly text: string; readonly y: number; readonly size: number }
interface Shown { readonly texts: readonly Text[]; readonly fills: readonly string[]; readonly lines: readonly string[] }
function shownIn(list: readonly Instruction[], down = 0, inside = false): Shown {
  const all = list.map((one): Shown => {
    if (one.kind === 'clip') return shownIn(one.inside, down, true)
    if (one.kind === 'group') return shownIn(one.inside, down + one.matrix[5], inside)
    if (one.kind === 'glyphs') return { texts: [{ text: one.text, y: down + (one.glyphs[0]?.y ?? 0), size: one.size }], fills: [], lines: [] }
    return { texts: [], fills: one.kind === 'path' && inside && one.fill !== undefined ? [one.path] : [], lines: one.kind === 'path' && inside && one.stroke !== undefined ? [one.path] : [] }
  })
  return { texts: all.flatMap((a) => a.texts), fills: all.flatMap((a) => a.fills), lines: all.flatMap((a) => a.lines) }
}
const drawn = (chart: Chart, width = 480, height = 288): Shown => shownIn(drawChart(chart, { x: 0, y: 0, width, height }, fonts, plainTheme()).instructions)
const pointsIn = (path: string): number => path.match(/[ML]/g)?.length ?? 0
const labelled: Steps[number] = [setChartText, { labels: { shows: ['value'], format: '"v"General' } }]
const y = (chart: Chart): { readonly least: number | undefined; readonly most: number | undefined } => { const { plot } = chart.spec; return plot.kind === 'axes' ? { least: plot.first.y.least, most: plot.first.y.most } : { least: undefined, most: undefined } }
const notes = (chart: Chart): string => chartSays(chart).notes.join('. ')

describe('charts look as they do in Office', () => {
  it('H14 shows a blank cell and #N/A as Excel does in its own pictures, for each kind and each setting', () => {
    const areas = ['area'], stackedArea = ['stacked_area', 'percent_area'], columns = ['column', 'bar'], stackedColumns = ['stacked_column', 'stacked_bar']
    const table: readonly (readonly [readonly string[], 'blank' | 'error', readonly string[], string, readonly number[]])[] = [
      [areas, 'blank', ['gap'], 'v6 v4 v2 v8', [4, 4]], [areas, 'blank', ['zero', 'joined'], 'v6 v4 v0 v2 v8', [10]], [areas, 'error', ['gap'], 'v6 v4 v2 v8', [4, 4]], [areas, 'error', ['zero', 'joined'], 'v6 v4 v2 v8', [10]],
      [stackedArea, 'blank', ['gap', 'zero', 'joined'], 'v6 v4 v0 v2 v8', [10]], [stackedArea, 'error', ['gap', 'zero', 'joined'], 'v6 v4 v2 v8', [10]],
      [['line'], 'blank', ['gap'], 'v6 v4 v2 v8', [2, 2]], [['line'], 'blank', ['zero'], 'v6 v4 v0 v2 v8', [5]], [['line'], 'blank', ['joined'], 'v6 v4 v2 v8', [4]], [['line'], 'error', ['gap', 'zero', 'joined'], 'v6 v4 v2 v8', [4]],
      [columns, 'blank', ['gap', 'joined'], 'v6 v4 v2 v8', [1, 1, 1, 1]], [columns, 'blank', ['zero'], 'v6 v4 v0 v2 v8', [1, 1, 1, 1]], [columns, 'error', ['gap', 'zero', 'joined'], 'v6 v4 #N/A v2 v8', [1, 1, 1, 1]],
      [stackedColumns, 'blank', ['gap', 'joined'], 'v6 v4 v2 v8', [1, 1, 1, 1]], [stackedColumns, 'blank', ['zero'], 'v6 v4 v0 v2 v8', [1, 1, 1, 1]], [stackedColumns, 'error', ['gap', 'joined'], 'v6 v4 v2 v8', [1, 1, 1, 1]], [stackedColumns, 'error', ['zero'], 'v6 v4 #N/A v2 v8', [1, 1, 1, 1]],
    ]
    for (const [kinds, what, settings, texts, pieces] of table) for (const kind of kinds) for (const blanks of settings) {
      const { texts: all, fills, lines } = drawn(made(kind, [6, 4, what === 'blank' ? null : failing, 2, 8], [labelled, [setChartStyle, { blanks }]])), said = all.map((t) => t.text).filter((t) => t.startsWith('v') || t === '#N/A')
      expect([said.join(' '), (kind === 'line' ? lines : fills).map(pointsIn)], `${kind}, ${what} as ${blanks}`).toEqual([texts, pieces])
    }
  })
  it('H14 leaves a zero percentage base undefined without hiding ordinary zero values', () => {
    for (const kind of ['percent_area', 'percent_bar', 'percent_column']) {
      const chart = made(kind, [6, 4, 0, 2, 8], [labelled]), picture = drawn(chart)
      expect(picture.texts.map((t) => t.text)).not.toContain('v0')
      expect(notes(chart)).toContain('zero base')
      if (kind === 'percent_area') expect(picture.fills.map(pointsIn)).toEqual([4, 4])
    }
    const ordinary = made('stacked_area', [6, 4, 0, 2, 8], [labelled])
    expect(drawn(ordinary).texts.map((t) => t.text)).toContain('v0')
    expect(notes(ordinary)).not.toContain('zero base')
  })
  it('H14 keeps whole-stack gaps and interpolates only interior blanks before normalizing', () => {
    const values = [10, 0, null, 40, null], other = [10, 10, 20, 30, 10]
    const show = (kind: string, areaBlanks: string) => made(kind, values, [labelled, [setChartStyle, { areaBlanks }]], other)
    const stacks = ({ spec }: Chart) => {
      if (spec.plot.kind !== 'axes') throw new Error('Expected a chart with axes')
      const group = spec.plot.groups[0], data = stackOf(group, 5, blanksOf(spec))
      return group.series.map((line) => data.get(line.number))
    }
    const omitted = show('stacked_area', 'gap')
    for (const layer of stacks(omitted)) expect(layer?.[2]).toBe('gap')
    const filled = show('stacked_area', 'interpolate'), [low, high] = stacks(filled)
    expect(low?.[1]).toEqual({ from: 0, to: 0 })
    expect(low?.[2]).toEqual({ from: 0, to: 20 })
    expect(high?.[2]).toEqual({ from: 20, to: 40 })
    expect(high?.[4]).toBe('gap')
    expect(notes(filled)).toContain('interpolated')
    const [base, second] = stacks(show('percent_area', 'interpolate'))
    expect(base?.[2]).toEqual({ from: 0, to: 0.5 })
    expect(second?.[2]).toEqual({ from: 0.5, to: 1 })
    expect(stacks(show('stacked_area', 'office'))[0]?.[2]).toEqual({ from: 0, to: 0 })
  })
  it('H06 starts an automatic axis above zero under columns, as Excel does, when the numbers lie close together', () => {
    const automatic: Steps[number] = [setAxis, { axis: 'values', least: null, shown: true, format: '"y"0' }], ticks = (values: readonly number[]): readonly string[] => drawn(made('column', values, [automatic])).texts.map((t) => t.text).filter((t) => /^-?y/.test(t))
    expect(ticks([90, 95, 100])).not.toContain('y0')
    expect(ticks([80, 95, 100])).toContain('y0')
    expect(ticks([-90, -95, -100])).toContain('y0')
  })
  it('H06 gives a new chart whose columns would not start at zero in Excel a minimum of zero, and no other chart', () => {
    expect(['column', 'bar', 'stacked_column', 'area', 'combo', 'stacked_with_totals'].map((kind) => { const { least } = y(kind === 'combo' ? comboOf([90, 95, 100]) : made(kind, [90, 95, 100])); return least })).toEqual([0, 0, 0, 0, 0, 0])
    expect([made('column', [90, 10]), made('column', [90, -5]), made('line', [90, 100]), made('percent_column', [90, 100]), made('column', [5, 5])].map((c) => y(c).least)).toEqual([undefined, undefined, undefined, undefined, undefined])
    expect(y(made('column', [-90, -100]))).toEqual({ least: undefined, most: 0 })
  })
  it('H06 does not cut a negative column off when new numbers come, keeps a chart at zero, and keeps what somebody asked for', () => {
    const next = (values: readonly number[]): Steps[number] => [setChartData, { data: { labels: values.map((_, i) => `L${i + 1}`), series: [{ name: 'One', values }] } }]
    expect(y(made('column', [90, 100], [next([90, -5])])).least).toBeUndefined()
    expect(y(made('column', [10, 100], [next([90, 100])])).least).toBe(0)
    expect(y(made('column', [90, 100], [[setAxis, { axis: 'values', least: null }], next([91, 100])])).least).toBeUndefined()
    expect(y(made('column', [90, 100], [[setAxis, { axis: 'values', least: 80 }], next([95, 100])])).least).toBe(80)
    expect(y(made('line', [90, 100], [[setSeries, { series: 'all', kind: 'column' }]])).least).toBe(0)
    expect(y(made('column', [90, 100], [[setAxis, { axis: 'values', log: 10 }]])).least).toBeUndefined()
  })
  it('H14 says where an axis starts when it is not zero, and why, and when numbers lie outside it', () => {
    const automatic: Steps[number] = [setAxis, { axis: 'values', least: null }]
    expect(notes(made('column', [90, 95, 100], [automatic]))).toContain('The value axis starts at about 85, not at 0, because it is automatic and the numbers lie close together')
    expect(notes(made('column', [90, 95, 100], [[setAxis, { axis: 'values', least: 80 }]]))).toContain('The value axis starts at 80, not at 0, because it was set so')
    expect(notes(made('column', [90, 95, 100]))).toBe('')
    expect(notes(made('column', [10, 95], [[setAxis, { axis: 'values', least: 20, most: 50 }]]))).toContain('Some numbers lie outside the value axis, which was set to start at 20 and end at 50')
    expect(notes(made('stacked_area', [1, null, 3]))).toContain('1 number is missing, and shown as zero')
    expect(notes(made('line', [1, failing, 3]))).toContain('1 value is an error, shown as a line across the gap')
  })
  it('H07 keeps the number under a negative column apart from the name of the column', () => {
    for (const height of [60, 120, 288]) {
      const { texts } = drawn(made('column', [40, -20, -35], [labelled]), 300, height), under = texts.find((t) => t.text === '-v35'), name = texts.find((t) => t.text === 'L3')
      expect((name?.y ?? 0) - (under?.y ?? 0), `at a height of ${height}`).toBeGreaterThan((name?.size ?? 99) * 0.95)
    }
  })
  it('H07 leaves out the numbers of the smallest slices where a pie has no room for all, so that none covers another', () => {
    const { texts } = drawn(made('pie', Array.from({ length: 40 }, (_, i) => i + 1), [[setChartText, { labels: { shows: ['value'], place: 'outside_end' } }]]), 300, 200), said = texts.map((t) => Number(t.text))
    expect(said).toContain(40)
    expect(said).not.toContain(1)
    expect(said.length).toBeGreaterThan(15)
  })
})
function comboOf(values: readonly number[]): Chart {
  const shelf = new ChartShelf('deck'), ready = addChart.prepare(shelf, { on: 'page', kind: 'combo', data: { labels: values.map(String), series: [{ name: 'One', values }, { name: 'Two', values: values.map((v) => v / 1_000) }] } }, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
  const files = shelf.charts.files(shelf.names[0] ?? ''), opened = files === undefined ? undefined : openChart(files)
  if (opened?.kind !== 'editable') throw new Error('The chart cannot be read')
  return opened.chart
}
