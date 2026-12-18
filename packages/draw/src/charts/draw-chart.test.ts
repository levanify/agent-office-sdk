import { isRefusal } from '@office/core'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setAxis } from '../edits/chart/set-axis.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { leftOutOnLog } from './change-axis.ts'
import type { Chart } from './chart.ts'
import { openChart } from './chart-files.ts'
import { drawChart, type DrawnChart } from './draw-chart.ts'
import { chartKinds, type ChartKind } from './new-chart.ts'
import { plainTheme } from './theme-colours.ts'

interface Text { readonly text: string; readonly x: number; readonly y: number }
interface Bar { readonly left: number; readonly right: number; readonly top: number; readonly bottom: number; readonly colour: string }
interface Path { readonly path: string; readonly filled: boolean; readonly clipped: boolean; readonly wide: number }
interface Seen { readonly paths: readonly Path[]; readonly chart: Chart; readonly drawn: DrawnChart; readonly texts: readonly Text[]; readonly bars: readonly Bar[]; readonly lines: readonly string[] }
type Input = Parameters<typeof addChart.prepare>[1]
let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url))) })

function flat(list: readonly Instruction[], across = 0, down = 0, clipped = false): readonly { readonly one: Instruction; readonly across: number; readonly down: number; readonly clipped: boolean }[] {
  return list.flatMap((one) => {
    if (one.kind === 'clip') return flat(one.inside, across, down, true)
    const upright = one.kind === 'group' && one.matrix[1] === 0
    return upright ? flat(one.inside, across + one.matrix[4], down + one.matrix[5], clipped) : one.kind === 'group' ? [] : [{ one, across, down, clipped }]
  })
}
const whole = /^M([\d.-]+) ([\d.-]+)H([\d.-]+)V([\d.-]+)H[\d.-]+Z$/
function look(kind: ChartKind, data: unknown, change?: (shelf: ChartShelf) => void, width = 480, height = 288): Seen {
  const shelf = new ChartShelf('deck'), input: Input = { on: 'page', kind, data }, ready = addChart.prepare(shelf, input, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.refused)
  ready.run(shelf)
  change?.(shelf)
  const files = shelf.charts.files(shelf.names[0] ?? ''), opened = files === undefined ? undefined : openChart(files)
  if (opened?.kind !== 'editable') throw new Error('The chart cannot be read')
  const drawn = drawChart(opened.chart, { x: 0, y: 0, width, height }, fonts, plainTheme()), all = flat(drawn.instructions)
  return {
    drawn, chart: opened.chart, paths: all.flatMap(({ one, clipped }) => (one.kind === 'path' ? [{ path: one.path, filled: one.fill !== undefined, clipped, wide: one.stroke?.width ?? 0 }] : [])),
    texts: all.flatMap(({ one, across, down }) => (one.kind === 'glyphs' ? [{ text: one.text, x: across + (one.glyphs[0]?.x ?? 0), y: down + (one.glyphs[0]?.y ?? 0) }] : [])),
    bars: all.flatMap(({ one, across, down }): readonly Bar[] => {
      const at = one.kind === 'path' && one.fill?.kind === 'solid' ? whole.exec(one.path)?.slice(1).map(Number) : undefined, [left = 0, top = 0, right = 0, bottom = 0] = at ?? []
      return at === undefined || one.kind !== 'path' || one.fill?.kind !== 'solid' || Math.abs(right - left) > width * 0.9 ? [] : [{ left: across + Math.min(left, right), right: across + Math.max(left, right), top: down + Math.min(top, bottom), bottom: down + Math.max(top, bottom), colour: one.fill.colour }]
    }),
    lines: all.flatMap(({ one }) => (one.kind === 'path' && one.stroke !== undefined && one.stroke.width > 1 ? [one.path] : [])),
  }
}
const change = (edit: { readonly prepare: typeof setAxis.prepare }, input: object) => (shelf: ChartShelf): void => {
  const ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.message)
  ready.run(shelf)
}
const high = (bar: Bar | undefined): number => (bar === undefined ? 0 : bar.bottom - bar.top)

describe('drawing charts', () => {
  it('H14 chooses round steps on the value axis, and starts columns at zero', () => {
    const { texts, bars } = look('column', { labels: Array.from({ length: 24 }, (_, i) => `M${i}`), series: [{ name: 'One', values: Array.from({ length: 24 }, (_, i) => [112, 187, 93, 190][i % 4] ?? 0) }] }), ticks = texts.map((t) => t.text)
    for (const tick of ['0', '20', '100', '180', '200']) expect(ticks).toContain(tick)
    expect(bars.length).toBe(24)
    expect(high(bars[1]) / high(bars[0])).toBeCloseTo(187 / 112, 1)
  })
  it('H14 hangs a negative column below the axis, and keeps its label beside it', () => {
    const { texts, bars } = look('column', { labels: ['A', 'B'], series: [{ name: 'One', values: [40, -20] }] }, change(setChartText, { labels: { shows: ['value'], place: 'outside_end' } }))
    expect(bars[1]?.top).toBeCloseTo(bars[0]?.bottom ?? 0, 0)
    const label = texts.find((t) => t.text === '-20' && Math.abs(t.x - ((bars[1]?.left ?? 0) + (bars[1]?.right ?? 0)) / 2) < 20)
    expect(label?.y).toBeGreaterThan(bars[1]?.bottom ?? Infinity)
  })
  it('H14 never writes one label of an axis over the next one', () => {
    const labels = Array.from({ length: 40 }, (_, i) => `Quarter ${i + 1}`), { texts } = look('column', { labels, series: [{ name: 'One', values: labels.map((_, i) => i + 1) }] }, change(setAxis, { axis: 'labels', turned: 0 }))
    const shown = texts.filter((t) => t.text.startsWith('Quarter')).toSorted((a, b) => a.x - b.x)
    expect(shown.length).toBeGreaterThan(2)
    for (const [i, t] of shown.entries()) if (i > 0) expect(t.x - (shown[i - 1]?.x ?? 0)).toBeGreaterThan(35)
  })
  it('H14 puts a second axis on the right with its own numbers', () => {
    const { texts } = look('combo', { labels: ['A', 'B', 'C'], series: [{ name: 'Revenue', values: [100, 200, 300] }, { name: 'Margin', values: [0.1, 0.2, 0.3], format: '0%' }] })
    expect(texts.filter((t) => /^\d+%$/.test(t.text)).every((t) => t.x > 400)).toBe(true)
    expect(texts.filter((t) => t.text === '300').every((t) => t.x < 80)).toBe(true)
  })
  it('H02 stands each step of a bridge on the one before it, also below zero', () => {
    const { bars } = look('bridge', { labels: ['Start', 'Loss', 'Gain', 'End'], series: [{ name: 'Step', values: [50, -80, 60, 30] }] }), zero = bars[0]?.bottom ?? 0, one = high(bars[0]) / 50
    const sorted = bars.toSorted((a, b) => a.left - b.left), columns = [...new Set(sorted.map((b) => Math.round(b.left)))].map((x) => sorted.filter((b) => Math.round(b.left) === x))
    expect(columns).toHaveLength(4)
    const loss = columns[1] ?? [], gain = columns[2] ?? [], heights = (list: readonly Bar[]): number => list.reduce((sum, b) => sum + high(b), 0)
    expect(Math.max(...loss.map((b) => b.bottom)) - zero).toBeCloseTo(30 * one, 0)
    expect(heights(loss)).toBeCloseTo(80 * one, 0)
    expect(heights(gain)).toBeCloseTo(60 * one, 0)
  })
  it('H01 leaves a gap in a line where a number is missing, and does not draw it as zero', () => {
    const { lines } = look('line', { labels: ['A', 'B', 'C', 'D', 'E'], series: [{ name: 'One', values: [1, 2, null, 4, 5] }] }), joined = look('line', { labels: ['A', 'B', 'C', 'D', 'E'], series: [{ name: 'One', values: [1, 2, null, 4, 5] }] }, change(setChartStyle, { blanks: 'joined' }))
    expect(lines.join('').split('M').length - 1).toBe(2)
    expect(joined.lines.join('').split('M').length - 1).toBe(1)
  })
  it('H02 says the growth a year from the first to the last number, and draws an arrow with its head', () => {
    const { texts, lines } = look('growth_line', { labels: ['2022', '2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 90, 140, 133.1] }] }), plain = look('line', { labels: ['2022', '2023', '2024', '2025'], series: [{ name: 'Revenue', values: [100, 90, 140, 133.1] }] })
    expect(texts.map((t) => t.text).join(' ')).toContain('CAGR +10.0%')
    expect(lines.length).toBeGreaterThanOrEqual(plain.lines.length)
  })
  it('H06 draws a log scale with equal steps between powers of ten', () => {
    const { bars } = look('column', { labels: ['A', 'B', 'C'], series: [{ name: 'One', values: [10, 100, 1_000] }] }, change(setAxis, { axis: 'values', log: 10, least: 1 }))
    expect(high(bars[1]) / high(bars[0])).toBeCloseTo(2, 1)
    expect(high(bars[2]) / high(bars[0])).toBeCloseTo(3, 1)
  })
  it('H15 puts each point of a scatter chart at its own x', () => {
    const { texts } = look('scatter', { points: [{ name: 'One', x: [1, 2, 10], y: [5.25, 6.25, 7.25] }, { name: 'Two', x: [3, 4], y: [8.25, 9.25] }] }, change(setChartText, { labels: { shows: ['value'], format: '0.00' } }))
    const at = (text: string): number => texts.find((t) => t.text === text)?.x ?? NaN
    expect((at('7.25') - at('6.25')) / (at('6.25') - at('5.25'))).toBeGreaterThan(6)
  })
  it('H01 refuses a chart without any number, and draws one point and 10,000 points', () => {
    expect(look('column', { labels: ['A'], series: [{ name: 'One', values: [5] }] }).bars).toHaveLength(1)
    expect(addChart.prepare(new ChartShelf('deck'), { on: 'page', kind: 'line', data: { labels: ['A', 'B'], series: [{ name: 'One', values: [null, null] }] } }, shelfContext())).toMatchObject({ refused: 'no_numbers' })
    const many = Array.from({ length: 10_000 }, (_, i) => (i * 37) % 1_000), started = process.threadCpuUsage(), { drawn } = look('line', { labels: many.map((_, i) => i), series: [{ name: 'One', values: many }] })
    expect(drawn.instructions.length).toBeGreaterThan(0)
    expect(process.threadCpuUsage(started).user / 1_000).toBeLessThan(3_000)
  })
  it('H14 draws every kind of chart it can make without leaving anything out', () => {
    const table = { labels: ['A', 'B', 'C'], series: [{ name: 'Low', values: [1, 2, 3] }, { name: 'High', values: [4, 5, 6] }] }, dots = { points: [{ name: 'One', x: [1, 2], y: [3, 4] }] }, sized = { points: [{ name: 'One', x: [1, 2], y: [3, 4], size: [5, 6] }] }
    for (const kind of chartKinds) {
      const { drawn } = look(kind, kind === 'scatter' ? dots : kind === 'bubble' ? sized : kind === 'bridge' ? { ...table, series: table.series.slice(0, 1) } : table)
      expect(drawn.notExact, kind).toEqual([])
      expect(drawn.instructions.length, kind).toBeGreaterThan(3)
    }
  })
  const one = (values: readonly (number | null)[]): object => ({ labels: values.map((_, i) => `L${i}`), series: [{ name: 'One', values }] }), numbers = (path: string): readonly number[] => [...path.matchAll(/-?(?:\d+(?:\.\d+)?(?:e[+-]?\d+)?|NaN|Infinity)/g)].map(([n]) => Number(n))
  const ticksOf = (seen: Seen): readonly string[] => seen.texts.filter((t) => /^-?[\d.]+$/.test(t.text) && t.x < 60).map((t) => t.text)
  it('H06 finds an axis for a very small chart that crosses zero, and for the largest numbers there are', () => {
    expect(look('column', one([-1, 1, 2]), undefined, 480, 32).bars).toHaveLength(3)
    for (const values of [[1e308, 1.7e308, 0], [-1.7e308, 1.7e308], [5e-324, 0], [1e15, 1e15 + 1]]) expect(look('line', one(values)).paths.flatMap((p) => numbers(p.path)).every(Number.isFinite), String(values)).toBe(true)
  })
  it('H06 keeps the smallest number of a log axis below a largest number that was asked for', () => {
    const { paths } = look('line', one([100, 120, 130]), change(setAxis, { axis: 'values', log: 10, most: 100 }))
    expect(paths.length).toBeGreaterThan(0)
    expect(paths.flatMap((p) => numbers(p.path)).every(Number.isFinite)).toBe(true)
  })
  it('H06 cuts a line off at the edge of the plot', () => {
    const line = look('line', one([10, 100, 20]), change(setAxis, { axis: 'values', least: 0, most: 30 })).paths.find((p) => p.wide > 2)
    expect(line).toMatchObject({ clipped: true })
  })
  it('H01 makes room on the axis for a blank that is drawn as zero', () => {
    const seen = look('line', one([100, null, 101]), change(setChartStyle, { blanks: 'zero' }))
    expect(ticksOf(seen)).toContain('0')
    expect(numbers(seen.paths.find((p) => p.wide > 2)?.path ?? '').every((n) => n < 480)).toBe(true)
  })
  it('H01 leaves a gap in an area where a number is missing, joins it, or drops to zero', () => {
    const fills = (blanks?: string): readonly (readonly number[])[] => look('area', one([10, 12, null, 30, 40]), blanks === undefined ? undefined : change(setChartStyle, { blanks })).paths.filter((p) => p.filled && p.clipped).map((p) => numbers(p.path))
    expect(fills().map((f) => f.length)).toEqual([8, 8])
    expect(fills('joined').map((f) => f.length)).toEqual([16])
    expect(fills('zero').map((f) => f.length)).toEqual([20])
  })
  it('H06 labels only the columns that a log axis can show', () => {
    const { texts, bars } = look('column', one([-1, 0, 20]), (shelf) => { change(setAxis, { axis: 'values', log: 10, least: 1, most: 100 })(shelf); change(setChartText, { labels: { shows: ['value'] } })(shelf) })
    expect(bars).toHaveLength(1)
    expect(texts.map((t) => t.text).filter((t) => ['-1', '0', '20'].includes(t))).toEqual(['20'])
  })
  it('H15 counts a point that neither log axis can show once', () => {
    const { chart } = look('scatter', { points: [{ name: 'One', x: [0, 2, 3], y: [0, 1, 10] }] }, (shelf) => { change(setAxis, { axis: 'x', log: 10 })(shelf); change(setAxis, { axis: 'y', log: 10 })(shelf) })
    expect(leftOutOnLog(chart)).toBe(1)
  })
})
