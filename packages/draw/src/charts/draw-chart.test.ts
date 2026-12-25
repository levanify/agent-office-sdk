import { chartSays } from './chart-says.ts'
import { each, isRefusal } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { setAxis } from '../edits/chart/set-axis.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setChartText } from '../edits/chart/set-chart-text.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { leftOutOnLog } from './change-axis.ts'
import { makeChart, type Chart } from './chart.ts'
import { openChart } from './chart-files.ts'
import { chartTargetAt, drawChart, type DrawnChart } from './draw-chart.ts'
import { chartKinds, kindData, type ChartKind, type KindData } from './chart-kinds.data.ts'
import { plainTheme } from './theme-colours.ts'

interface Text {
  readonly text: string
  readonly x: number
  readonly y: number
}
interface Bar {
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
  readonly colour: string
}
interface Path {
  readonly path: string
  readonly filled: boolean
  readonly clipped: boolean
  readonly wide: number
}
interface Seen {
  readonly paths: readonly Path[]
  readonly chart: Chart
  readonly drawn: DrawnChart
  readonly texts: readonly Text[]
  readonly bars: readonly Bar[]
  readonly lines: readonly string[]
}
type Input = Parameters<typeof addChart.prepare>[1]
let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)))
})

function flat(
  list: readonly Instruction[],
  across = 0,
  down = 0,
  clipped = false,
): readonly { readonly one: Instruction; readonly across: number; readonly down: number; readonly clipped: boolean }[] {
  return list.flatMap((one) => {
    if (one.kind === 'clip') return flat(one.inside, across, down, true)
    const upright = one.kind === 'group' && one.matrix[1] === 0
    return upright
      ? flat(one.inside, across + one.matrix[4], down + one.matrix[5], clipped)
      : one.kind === 'group'
        ? []
        : [{ one, across, down, clipped }]
  })
}
const whole = /^M([\d.-]+) ([\d.-]+)H([\d.-]+)V([\d.-]+)H[\d.-]+Z$/
function look(
  kind: ChartKind,
  data: unknown,
  change?: (shelf: ChartShelf) => void,
  width = 480,
  height = 288,
  mend: (xml: Element) => Element = (xml) => xml,
): Seen {
  const shelf = new ChartShelf('deck'),
    input: Input = { on: 'page', kind, data },
    ready = addChart.prepare(shelf, input, shelfContext())
  if (isRefusal(ready)) throw new Error(ready.refused)
  ready.run(shelf)
  change?.(shelf)
  const files = shelf.charts.files(shelf.names[0] ?? ''),
    opened = files === undefined ? undefined : openChart({ ...files, xml: mend(files.xml) })
  if (opened?.kind !== 'editable') throw new Error('The chart cannot be read')
  const drawn = drawChart(opened.chart, { x: 0, y: 0, width, height }, fonts, plainTheme()),
    all = flat(drawn.instructions)
  return {
    drawn,
    chart: opened.chart,
    paths: all.flatMap(({ one, clipped }) =>
      one.kind === 'path'
        ? [{ path: one.path, filled: one.fill !== undefined, clipped, wide: one.stroke?.width ?? 0 }]
        : [],
    ),
    texts: all.flatMap(({ one, across, down }) =>
      one.kind === 'glyphs'
        ? [{ text: one.text, x: across + (one.glyphs[0]?.x ?? 0), y: down + (one.glyphs[0]?.y ?? 0) }]
        : [],
    ),
    bars: all.flatMap(({ one, across, down }): readonly Bar[] => {
      const at =
          one.kind === 'path' && one.fill?.kind === 'solid' ? whole.exec(one.path)?.slice(1).map(Number) : undefined,
        [left = 0, top = 0, right = 0, bottom = 0] = at ?? []
      return at === undefined ||
        one.kind !== 'path' ||
        one.fill?.kind !== 'solid' ||
        Math.abs(right - left) > width * 0.9
        ? []
        : [
            {
              left: across + Math.min(left, right),
              right: across + Math.max(left, right),
              top: down + Math.min(top, bottom),
              bottom: down + Math.max(top, bottom),
              colour: one.fill.colour,
            },
          ]
    }),
    lines: all.flatMap(({ one }) =>
      one.kind === 'path' && one.stroke !== undefined && one.stroke.width > 1 ? [one.path] : [],
    ),
  }
}
const change =
  (edit: { readonly prepare: typeof setAxis.prepare }, input: object) =>
  (shelf: ChartShelf): void => {
    const ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
    if (isRefusal(ready)) throw new Error(ready.message)
    ready.run(shelf)
  }
const high = (bar: Bar | undefined): number => (bar === undefined ? 0 : bar.bottom - bar.top)

describe('drawing charts', () => {
  it('H14 chooses round steps on the value axis, and starts columns at zero', () => {
    const { texts, bars } = look('column', {
        labels: Array.from({ length: 24 }, (_, i) => `M${i}`),
        series: [{ name: 'One', values: Array.from({ length: 24 }, (_, i) => [112, 187, 93, 190][i % 4] ?? 0) }],
      }),
      ticks = texts.map((t) => t.text)
    for (const tick of ['0', '20', '100', '180', '200']) expect(ticks).toContain(tick)
    expect(bars.length).toBe(24)
    expect(high(bars[1]) / high(bars[0])).toBeCloseTo(187 / 112, 1)
  })
  it('H14 hangs a negative column below the axis, and keeps its label beside it', () => {
    const { texts, bars } = look(
      'column',
      { labels: ['A', 'B'], series: [{ name: 'One', values: [40, -20] }] },
      change(setChartText, { labels: { shows: ['value'], place: 'outside_end' } }),
    )
    expect(bars[1]?.top).toBeCloseTo(bars[0]?.bottom ?? 0, 0)
    const label = texts.find(
      (t) => t.text === '-20' && Math.abs(t.x - ((bars[1]?.left ?? 0) + (bars[1]?.right ?? 0)) / 2) < 20,
    )
    expect(label?.y).toBeGreaterThan(bars[1]?.bottom ?? Infinity)
  })
  it('H14 never writes one label of an axis over the next one', () => {
    const labels = Array.from({ length: 40 }, (_, i) => `Quarter ${i + 1}`),
      { texts } = look(
        'column',
        { labels, series: [{ name: 'One', values: labels.map((_, i) => i + 1) }] },
        change(setAxis, { axis: 'labels', turned: 0 }),
      )
    const shown = texts.filter((t) => t.text.startsWith('Quarter')).toSorted((a, b) => a.x - b.x)
    expect(shown.length).toBeGreaterThan(2)
    for (const [i, t] of shown.entries()) if (i > 0) expect(t.x - (shown[i - 1]?.x ?? 0)).toBeGreaterThan(35)
  })
  it('H14 colours the line of an axis and spaces labels by date or evenly', () => {
    const days = [47_212, 47_193, 47_213, 47_194, 47_200],
      data = { labels: days, labelFormat: 'yyyy-mm-dd', series: [{ name: 'One', values: [18, 12, 25, 16, 22] }] },
      firstBars = (more: object) =>
        look('column', data, change(setAxis, { axis: 'labels', ...more })).bars.map((bar) => bar.left)
    const even = firstBars({ byDate: false }),
      dated = firstBars({ byDate: true })
    expect((even[1] ?? 0) - (even[0] ?? 0)).toBeCloseTo((even[2] ?? 0) - (even[1] ?? 0), 0)
    expect(Math.min(...dated)).toBe(dated[1])
    expect((dated[3] ?? 0) - (dated[1] ?? 0)).toBeLessThan((dated[4] ?? 0) - (dated[3] ?? 0))
    const { lines } = look(
      'column',
      data,
      change(setAxis, { axis: 'values', shown: true, line: '#574936', lineWidth: 2, marks: 'out' }),
    )
    expect(lines.length).toBeGreaterThan(0)
  })
  it('H14 puts a second axis on the right with its own numbers', () => {
    const { texts } = look('combo', {
      labels: ['A', 'B', 'C'],
      series: [
        { name: 'Revenue', values: [100, 200, 300] },
        { name: 'Margin', values: [0.1, 0.2, 0.3], format: '0%' },
      ],
    })
    expect(texts.filter((t) => /^\d+%$/.test(t.text)).every((t) => t.x > 400)).toBe(true)
    expect(texts.filter((t) => t.text === '300').every((t) => t.x < 80)).toBe(true)
  })
  it('H02 stands each step of a bridge on the one before it, also below zero', () => {
    const { bars } = look('bridge', {
        labels: ['Start', 'Loss', 'Gain', 'End'],
        series: [{ name: 'Step', values: [50, -80, 60, 30] }],
      }),
      zero = bars[0]?.bottom ?? 0,
      one = high(bars[0]) / 50
    const sorted = bars.toSorted((a, b) => a.left - b.left),
      columns = [...new Set(sorted.map((b) => Math.round(b.left)))].map((x) =>
        sorted.filter((b) => Math.round(b.left) === x),
      )
    expect(columns).toHaveLength(4)
    const loss = columns[1] ?? [],
      gain = columns[2] ?? [],
      heights = (list: readonly Bar[]): number => list.reduce((sum, b) => sum + high(b), 0)
    expect(Math.max(...loss.map((b) => b.bottom)) - zero).toBeCloseTo(30 * one, 0)
    expect(heights(loss)).toBeCloseTo(80 * one, 0)
    expect(heights(gain)).toBeCloseTo(60 * one, 0)
  })
  it('H01 leaves a gap in a line where a number is missing, and does not draw it as zero', () => {
    const { lines } = look('line', {
        labels: ['A', 'B', 'C', 'D', 'E'],
        series: [{ name: 'One', values: [1, 2, null, 4, 5] }],
      }),
      joined = look(
        'line',
        { labels: ['A', 'B', 'C', 'D', 'E'], series: [{ name: 'One', values: [1, 2, null, 4, 5] }] },
        change(setChartStyle, { blanks: 'joined' }),
      )
    expect(lines.join('').split('M').length - 1).toBe(2)
    expect(joined.lines.join('').split('M').length - 1).toBe(1)
  })
  it('H02 says the growth a year from the first to the last number, and draws an arrow with its head', () => {
    const { texts, lines } = look('growth_line', {
        labels: ['2022', '2023', '2024', '2025'],
        series: [{ name: 'Revenue', values: [100, 90, 140, 133.1] }],
      }),
      plain = look('line', {
        labels: ['2022', '2023', '2024', '2025'],
        series: [{ name: 'Revenue', values: [100, 90, 140, 133.1] }],
      })
    expect(texts.map((t) => t.text).join(' ')).toContain('CAGR +10.0%')
    expect(lines.length).toBeGreaterThanOrEqual(plain.lines.length)
  })
  it('H06 draws a log scale with equal steps between powers of ten', () => {
    const { bars } = look(
      'column',
      { labels: ['A', 'B', 'C'], series: [{ name: 'One', values: [10, 100, 1_000] }] },
      change(setAxis, { axis: 'values', log: 10, least: 1 }),
    )
    expect(high(bars[1]) / high(bars[0])).toBeCloseTo(2, 1)
    expect(high(bars[2]) / high(bars[0])).toBeCloseTo(3, 1)
  })
  it('H15 puts each point of a scatter chart at its own x', () => {
    const { texts } = look(
      'scatter',
      {
        points: [
          { name: 'One', x: [1, 2, 10], y: [5.25, 6.25, 7.25] },
          { name: 'Two', x: [3, 4], y: [8.25, 9.25] },
        ],
      },
      change(setChartText, { labels: { shows: ['value'], format: '0.00' } }),
    )
    const at = (text: string): number => texts.find((t) => t.text === text)?.x ?? NaN
    expect((at('7.25') - at('6.25')) / (at('6.25') - at('5.25'))).toBeGreaterThan(6)
  })
  it('H01 refuses a chart without any number, and draws one point and 10,000 points', () => {
    expect(look('column', { labels: ['A'], series: [{ name: 'One', values: [5] }] }).bars).toHaveLength(1)
    expect(
      addChart.prepare(
        new ChartShelf('deck'),
        { on: 'page', kind: 'line', data: { labels: ['A', 'B'], series: [{ name: 'One', values: [null, null] }] } },
        shelfContext(),
      ),
    ).toMatchObject({ refused: 'no_numbers' })
    const many = Array.from({ length: 10_000 }, (_, i) => (i * 37) % 1_000),
      started = process.threadCpuUsage(),
      { drawn } = look('line', { labels: many.map((_, i) => i), series: [{ name: 'One', values: many }] })
    expect(drawn.instructions.length).toBeGreaterThan(0)
    expect(process.threadCpuUsage(started).user / 1_000).toBeLessThan(3_000)
  })
  it('H14 draws every kind of chart it can make without leaving anything out', () => {
    const labels = ['A', 'B', 'C'],
      low = { name: 'Low', values: [1, 2, 3] },
      high = { name: 'High', values: [4, 5, 6] },
      open = { name: 'Open', values: [2, 4, 3] },
      close = { name: 'Close', values: [3, 3, 5] }
    const samples: Readonly<Record<KindData, object>> = {
      series: { labels, series: [low, high] },
      one_series: { labels, series: [low] },
      bounds: { labels, series: [low, high] },
      dial: { labels: ['Now', 'Poor', 'Good', 'Most'], series: [{ name: 'Score', values: [6, 0, 5, 10] }] },
      points: { points: [{ name: 'One', x: [1, 2], y: [3, 4] }] },
      sized_points: { points: [{ name: 'One', x: [1, 2], y: [3, 4], size: [5, 6] }] },
      candlestick: { labels, series: [open, high, low, close] },
      high_low_close: { labels, series: [high, low, close] },
    }
    for (const kind of chartKinds) {
      const { drawn } = look(kind, samples[kindData[kind]])
      expect(drawn.notExact, kind).toEqual([])
      expect(drawn.instructions.length, kind).toBeGreaterThan(3)
    }
  })
  const one = (values: readonly (number | null)[]): object => ({
    labels: values.map((_, i) => `L${i}`),
    series: [{ name: 'One', values }],
  })
  const numbers = (path: string): readonly number[] =>
    [...path.matchAll(/-?(?:\d+(?:\.\d+)?(?:e[+-]?\d+)?|NaN|Infinity)/g)].map(([n]) => Number(n))
  const ticksOf = (seen: Seen): readonly string[] =>
    seen.texts.filter((t) => /^-?[\d.]+$/.test(t.text) && t.x < 60).map((t) => t.text)
  it('H14 writes the number of each line of the axis, also where they stand half a step apart', () => {
    expect(ticksOf(look('line', one([1, 2, 3])))).toEqual(['0', '0.5', '1', '1.5', '2', '2.5', '3', '3.5'])
  })
  it('H06 finds an axis for a very small chart that crosses zero, and for the largest numbers there are', () => {
    expect(look('column', one([-1, 1, 2]), undefined, 480, 32).bars).toHaveLength(3)
    for (const values of [
      [1e308, 1.7e308, 0],
      [-1.7e308, 1.7e308],
      [5e-324, 0],
      [1e15, 1e15 + 1],
    ])
      expect(
        look('line', one(values))
          .paths.flatMap((p) => numbers(p.path))
          .every(Number.isFinite),
        String(values),
      ).toBe(true)
  })
  it('H06 keeps the smallest number of a log axis below a largest number that was asked for', () => {
    const { paths } = look('line', one([100, 120, 130]), change(setAxis, { axis: 'values', log: 10, most: 100 }))
    expect(paths.length).toBeGreaterThan(0)
    expect(paths.flatMap((p) => numbers(p.path)).every(Number.isFinite)).toBe(true)
  })
  it('H06 cuts a line off at the edge of the plot', () => {
    const line = look('line', one([10, 100, 20]), change(setAxis, { axis: 'values', least: 0, most: 30 })).paths.find(
      (p) => p.wide > 2,
    )
    expect(line).toMatchObject({ clipped: true })
  })
  it('H01 makes room on the axis for a blank that is drawn as zero', () => {
    const seen = look('line', one([100, null, 101]), change(setChartStyle, { blanks: 'zero' }))
    expect(ticksOf(seen)).toContain('0')
    expect(numbers(seen.paths.find((p) => p.wide > 2)?.path ?? '').every((n) => n < 480)).toBe(true)
  })
  it('H01 leaves a gap in an area where a number is missing, or drops to zero, also when it should be joined', () => {
    const fills = (blanks?: string): readonly (readonly number[])[] =>
      look('area', one([10, 12, null, 30, 40]), blanks === undefined ? undefined : change(setChartStyle, { blanks }))
        .paths.filter((p) => p.filled && p.clipped)
        .map((p) => numbers(p.path))
    expect(fills().map((f) => f.length)).toEqual([8, 8])
    expect(fills('joined').map((f) => f.length)).toEqual([20])
    expect(fills('zero').map((f) => f.length)).toEqual([20])
  })
  it('H06 labels only the columns that a log axis can show', () => {
    const { texts, bars } = look('column', one([-1, 0, 20]), (shelf) => {
      change(setAxis, { axis: 'values', log: 10, least: 1, most: 100 })(shelf)
      change(setChartText, { labels: { shows: ['value'] } })(shelf)
    })
    expect(bars).toHaveLength(1)
    expect(texts.map((t) => t.text).filter((t) => ['-1', '0', '20'].includes(t))).toEqual(['20'])
  })
  it('H15 counts a point that neither log axis can show once', () => {
    const { chart } = look('scatter', { points: [{ name: 'One', x: [0, 2, 3], y: [0, 1, 10] }] }, (shelf) => {
      change(setAxis, { axis: 'x', log: 10 })(shelf)
      change(setAxis, { axis: 'y', log: 10 })(shelf)
    })
    expect(leftOutOnLog(chart)).toBe(1)
  })
  it('H06 starts columns where the axis of labels crosses, as Office does', () => {
    const { bars } = look('column', one([90, 40]), change(setAxis, { axis: 'labels', crosses: 50 }))
    expect(bars[0]?.bottom).toBeCloseTo(bars[1]?.top ?? 0, 3)
    expect(high(bars[0]) / high(bars[1])).toBeCloseTo(4, 3)
  })
  const within = (e: Element, name: string, change: (found: Element) => Element): Element =>
    e.name === name
      ? change(e)
      : { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : within(c, name, change))) }
  it('H01 goes through dates in their order, whatever the order of the rows, also with 200,000 of them', () => {
    const mixed = new Map([
        ['45100', '45300'],
        ['45300', '45100'],
        ['1', '3'],
        ['3', '1'],
      ]),
      swapped = (xml: Element): Element =>
        within(xml, 'c:v', (v) => ({
          ...v,
          children: v.children.map((c) => (typeof c === 'string' ? (mixed.get(c) ?? c) : c)),
        }))
    const line = look(
        'line',
        { labels: [45_100, 45_200, 45_300], labelFormat: 'd mmm yy', series: [{ name: 'One', values: [1, 2, 3] }] },
        undefined,
        480,
        288,
        swapped,
      ).paths.find((p) => p.wide > 2),
      [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = numbers(line?.path ?? '')
    expect(x2 > x1 && y2 < y1).toBe(true)
    const days = Array.from({ length: 200_000 }, (_, i) => 20_000 + i / 10),
      { chart } = look('line', {
        labels: [45_100, 45_200],
        labelFormat: 'd mmm yy',
        series: [{ name: 'One', values: [1, 2] }],
      }),
      { plot } = chart.spec
    if (plot.kind !== 'axes') throw new Error('It has no axes')
    const many = makeChart({
      ...chart.spec,
      plot: {
        ...plot,
        rows: { keys: days.map((_, i) => i), labels: { ...plot.rows.labels, levels: [days] } },
        groups: each(plot.groups, (g) => ({
          ...g,
          series: each(g.series, (s) => ({ ...s, values: { ...s.values, values: days } })),
        })),
      },
    })
    if (isRefusal(many)) throw new Error(many.message)
    expect(
      drawChart(many, { x: 0, y: 0, width: 480, height: 288 }, fonts, plainTheme()).instructions.length,
    ).toBeGreaterThan(3)
  })
  it('H14 joins a line over #N/A, as Office does, unless the chart says that errors are blank', () => {
    const broken = (xml: Element): Element =>
        within(xml, 'c:v', (v) => (v.children[0] === '77' ? { ...v, children: ['#N/A'] } : v)),
      pieces = (mend: (xml: Element) => Element): number =>
        (look('line', one([1, 2, 77, 4, 5]), undefined, 480, 288, mend)
          .paths.find((p) => p.wide > 2)
          ?.path.split('M').length ?? 0) - 1
    const asBlank = (xml: Element): Element =>
      within(broken(xml), 'c:chart', (chart) => ({
        ...chart,
        children: [
          ...chart.children,
          element('c:extLst', {}, [
            element('c:ext', { uri: '{56B9EC1D-385E-4148-901F-78D8002777C0}' }, [
              element(
                'c16r3:dataDisplayOptions16',
                { 'xmlns:c16r3': 'http://schemas.microsoft.com/office/drawing/2017/03/chart' },
                [element('c16r3:dispNaAsBlank', { val: '1' })],
              ),
            ]),
          ]),
        ],
      }))
    expect(
      look('line', one([1, 2, 77, 4, 5]), undefined, 480, 288, broken).paths.filter((p) => p.wide > 2),
    ).toHaveLength(1)
    expect(pieces(broken)).toBe(1)
    expect(
      look('line', one([1, 2, 77, 4, 5]), undefined, 480, 288, asBlank).paths.filter((p) => p.wide > 2),
    ).toHaveLength(2)
  })
  it('H14 measures a trend line on the axis of its own series', () => {
    const trended = (xml: Element): Element =>
      within(xml, 'c:lineChart', (group) =>
        within(group, 'c:ser', (s) => {
          const at = s.children.findIndex((c) => typeof c !== 'string' && (c.name === 'c:cat' || c.name === 'c:val'))
          return {
            ...s,
            children: [
              ...s.children.slice(0, at),
              element('c:trendline', {}, [
                element('c:trendlineType', { val: 'linear' }),
                element('c:dispRSqr', { val: '0' }),
                element('c:dispEq', { val: '0' }),
              ]),
              ...s.children.slice(at),
            ],
          }
        }),
      )
    const { paths } = look(
        'combo',
        {
          labels: ['A', 'B', 'C'],
          series: [
            { name: 'Revenue', values: [100, 200, 300] },
            { name: 'Margin', values: [0.1, 0.2, 0.3] },
          ],
        },
        undefined,
        480,
        288,
        trended,
      ),
      trend = paths.find((p) => p.wide === 1.5),
      line = paths.find((p) => p.wide > 2)
    const [x = 0, y = 0] = numbers(line?.path ?? ''),
      [tx = 9, ty = 9] = numbers(trend?.path ?? '')
    expect([tx, ty].map(Math.round)).toEqual([x, y].map(Math.round))
  })
  it('H14 keeps the labels of a pie with many slices inside the chart, and beside the pie', () => {
    const { texts } = look(
      'pie',
      one(Array.from({ length: 60 }, (_, i) => i + 1)),
      change(setChartText, { labels: { shows: ['value'], place: 'outside_end' } }),
    )
    for (const t of texts) expect(t.y > 0 && t.y < 288, `${t.text} at ${t.y}`).toBe(true)
  })

  it('H14 draws an editable linear fit and paired errors skipping the missing point after Office exchange', () => {
    const intervals = { minus: [2, 3, 4, 1], plus: [4, 3, 8, 6] }
    const data = { labels: ['A', 'B', 'C', 'D'], series: [{ name: 'Volume', values: [10, null, 14, 16] }] }
    const add = change(setSeries, { series: 'Volume', fit: 'linear', errors: intervals })
    const { paths, chart } = look('line', data, add)
    const plot = chart.spec.plot,
      saved = plot.kind === 'axes' ? plot.groups[0].series[0].kept.map((e) => e.name) : []
    expect(saved).toEqual(expect.arrayContaining(['c:trendline', 'c:errBars']))
    const bars = paths.filter((p) => p.clipped && p.path.split('M').length === 4 && p.wide === 1)
    expect(bars).toHaveLength(3)
    const heights = bars.map((bar) => {
      const [, a = 0, , b = 0] = numbers(bar.path)
      return Math.abs(a - b)
    })
    expect((heights[1] ?? 0) / (heights[0] ?? 1)).toBeCloseTo(2)
    const trend = paths.find((p) => p.clipped && p.wide === 1.5)
    const [x = 0, y = 0, endX = 0, endY = 0] = numbers(trend?.path ?? '')
    expect(endX).toBeGreaterThan(x)
    expect(y - endY).toBeCloseTo(heights[0] ?? 0)
    const cleared = look('line', data, (shelf) => {
      add(shelf)
      change(setSeries, { series: 'Volume', errors: null, fit: null })(shelf)
    })
    expect(cleared.paths).toEqual(look('line', data).paths)
    const invalid =
      (input: object) =>
      (shelf: ChartShelf): void => {
        expect(
          setSeries.prepare(shelf, { chart: shelf.names[0], series: 'Volume', ...input }, shelfContext()),
        ).toMatchObject({ refused: 'invalid' })
      }
    look('line', data, invalid({ errors: { ...intervals, plus: [1] } }))
    look('pie', data, invalid({ fit: 'linear' }))
  })

  it('H14 draws every kind of trend line through numbers that follow it exactly', () => {
    const drawn = (values: readonly number[], fit: object | string) => {
      const { paths } = look('line', one([...values]), change(setSeries, { series: 1, fit }))
      const trend = numbers(paths.find((p) => p.clipped && p.wide === 1.5)?.path ?? ''),
        line = numbers(
          paths.find((p) => p.clipped && p.wide !== 1.5 && p.path.split('L').length === values.length)?.path ?? '',
        )
      return {
        first: trend.slice(0, 2),
        last: trend.slice(-2),
        start: line.slice(0, 2),
        end: line.slice(-2),
        count: trend.length / 2,
      }
    }
    const x = [1, 2, 3, 4, 5, 6]
    for (const [fit, values] of [
      ['exponential', x.map((n) => 3 * Math.exp(n / 2))],
      ['logarithmic', x.map((n) => 2 + 5 * Math.log(n))],
      ['power', x.map((n) => 4 * n ** 1.5)],
      [{ kind: 'polynomial', order: 3 }, x.map((n) => n ** 3 - 6 * n ** 2 + 20)],
    ] as const) {
      const { first, last, start, end, count } = drawn(values, fit)
      expect(count, JSON.stringify(fit)).toBeGreaterThan(20)
      expect([...first, ...last].map((n) => n.toFixed(2))).toEqual([...start, ...end].map((n) => n.toFixed(2)))
    }
    expect(drawn([2, 4, 6, 8], { kind: 'moving_average', over: 3 }).count).toBe(2)
  })
  it('H14 fades columns and single slices from one colour to another, and stops', () => {
    const fades = (chart: Parameters<typeof JSON.stringify>[0]): number =>
      JSON.stringify(chart).split('a:gradFill').length - 1
    const { chart, drawn } = look(
      'column',
      one([3, 5]),
      change(setSeries, { series: 1, colour: '#112233', fade: { to: '#AABBCC' } }),
    )
    expect(fades(chart.spec)).toBe(1)
    expect(JSON.stringify(drawn.instructions)).toContain('"kind":"linear"')
    const pie = look(
      'pie',
      one([3, 5]),
      change(setSeries, { series: 1, points: [{ point: 2, colour: '#112233', fade: { to: '#AABBCC', angle: 0 } }] }),
    )
    expect(fades(pie.chart.spec)).toBe(1)
    const back = look('column', one([3, 5]), (shelf) => {
      change(setSeries, { series: 1, colour: '#112233', fade: { to: '#AABBCC' } })(shelf)
      change(setSeries, { series: 1, fade: null })(shelf)
    })
    expect(fades(back.chart.spec)).toBe(0)
    expect(JSON.stringify(back.chart.spec)).toContain('112233')
    look('line', one([1, 2, 3]), (shelf) => {
      expect(
        setSeries.prepare(shelf, { chart: shelf.names[0], series: 1, fade: { to: '#AABBCC' } }, shelfContext()),
      ).toMatchObject({ refused: 'invalid' })
    })
  })
  it('H14 leaves a series or a point unpainted when its colour is none, and paints it again', () => {
    const painted = (edits: Parameters<typeof look>[2]): number =>
      JSON.stringify(look('column', one([3, 5]), edits).drawn.instructions).split('#112233').length - 1
    const all = painted(change(setSeries, { series: 1, colour: '#112233' }))
    expect(all).toBeGreaterThan(1)
    expect(
      painted((shelf) => {
        change(setSeries, { series: 1, colour: '#112233' })(shelf)
        change(setSeries, { series: 1, points: [{ point: 2, colour: 'none' }] })(shelf)
      }),
    ).toBe(all - 1)
    expect(
      painted((shelf) => {
        change(setSeries, { series: 1, colour: '#112233' })(shelf)
        change(setSeries, { series: 1, colour: 'none' })(shelf)
      }),
    ).toBe(0)
    expect(
      painted((shelf) => {
        change(setSeries, { series: 1, colour: 'none' })(shelf)
        change(setSeries, { series: 1, colour: '#112233' })(shelf)
      }),
    ).toBe(all)
    expect(look('line', one([1, 2, 3]), change(setSeries, { series: 1, colour: 'none' })).paths).toBeDefined()
  })
  it('H14 joins the points of a scatter chart when its line gets a width', () => {
    const points = { points: [{ name: 'Path', x: [1, 2, 3], y: [2, 5, 3] }] },
      joined = (paths: readonly { readonly path: string; readonly clipped?: boolean }[]) =>
        paths.filter((p) => p.path.split('L').length === 3).length
    expect(joined(look('scatter', points).paths)).toBe(0)
    expect(joined(look('scatter', points, change(setSeries, { series: 1, width: 2 })).paths)).toBe(1)
  })
  it('H14 gives a trend line its own name, colour and width, and changes the one that is there', () => {
    const { chart } = look('line', one([3, 5, 4, 8]), (shelf) => {
      change(setSeries, { series: 1, fit: { kind: 'polynomial', name: 'Path', colour: '#BE123C', width: 3 } })(shelf)
      change(setSeries, { series: 1, fit: { kind: 'polynomial', order: 3 } })(shelf)
    })
    const kept = chart.spec.plot.kind === 'axes' ? chart.spec.plot.groups[0].series[0].kept : []
    expect(kept).toHaveLength(1)
    expect(kept[0]?.children.map((e) => (typeof e === 'string' ? e : e.name))).toEqual([
      'c:name',
      'c:spPr',
      'c:trendlineType',
      'c:order',
      'c:dispRSqr',
      'c:dispEq',
    ])
    expect(JSON.stringify(kept[0])).toContain('BE123C')
    expect(JSON.stringify(kept[0])).toContain('38100')
  })
  it('H14 refuses a trend line whose settings belong to another kind or that has too few points', () => {
    const refused =
      (fit: object) =>
      (shelf: ChartShelf): void => {
        expect(setSeries.prepare(shelf, { chart: shelf.names[0], series: 1, fit }, shelfContext())).toMatchObject({
          refused: 'invalid',
        })
      }
    look('line', one([1, 2, 3]), refused({ kind: 'linear', order: 3 }))
    look('line', one([1, 2, 3]), refused({ kind: 'power', over: 3 }))
    look('line', one([1, 2, 3]), refused({ kind: 'moving_average', over: 3 }))
  })

  it('H14 preserves imported fits, captions and formatting when a linear fit is enabled twice or removed', () => {
    const imported = element('c:trendline', {}, [
      element('c:name', {}, ['Forecast']),
      element('c:trendlineType', { val: 'exp' }),
    ])
    const linear = element('c:trendline', {}, [
      element('c:name', {}, ['Base case']),
      element('c:trendlineType', { val: 'linear' }),
      element('c:dispEq', { val: '1' }),
    ])
    for (const fit of ['linear', null]) {
      const { chart } = look('line', one([1, 2, 3]), (shelf) => {
        const name = shelf.names[0] ?? '',
          files = shelf.charts.files(name)
        if (files === undefined) throw new Error('Missing chart')
        const xml = within(files.xml, 'c:ser', (s) => {
          const at = s.children.findIndex((part) => typeof part !== 'string' && part.name === 'c:cat')
          return { ...s, children: [...s.children.slice(0, at), imported, linear, ...s.children.slice(at)] }
        })
        shelf.charts.put(name, { ...files, xml })
        change(setSeries, { series: 1, fit, errors: { fixed: 1 } })(shelf)
      })
      const kept = chart.spec.plot.kind === 'axes' ? chart.spec.plot.groups[0].series[0].kept : []
      expect(kept.filter((e) => e.name === 'c:trendline')).toEqual(fit === null ? [] : [imported, linear])
    }
  })
})

it('H14 uses painted column and bar rectangles as point targets and identifies their categories and axes', () => {
  for (const kind of ['column', 'bar', 'stacked_column', 'stacked_bar'] as const) {
    const data = {
      labels: ['North', 'South'],
      series: [
        { name: 'Sales', values: [4, 8] },
        { name: 'Cost', values: [1, 3] },
      ],
    }
    const { bars, drawn } = look(kind, data)
    expect(drawn.targets).toHaveLength(4)
    for (const region of drawn.targets) {
      const { x, y, width, height } = region.frame
      expect(
        bars.some(
          (b) =>
            Math.abs(b.left - x) < 0.01 &&
            Math.abs(b.right - x - width) < 0.01 &&
            Math.abs(b.top - y) < 0.01 &&
            Math.abs(b.bottom - y - height) < 0.01,
        ),
      ).toBe(true)
      expect(chartTargetAt(drawn.targets, { x: x + width / 2, y: y + height / 2 })).toEqual(region)
      expect(region.value).toBe(data.series[region.series - 1]?.values[region.point - 1])
      expect(region.axis).toBe('first')
    }
    expect(chartTargetAt(drawn.targets, { x: -1, y: -1 })).toBeUndefined()
  }
  const { drawn } = look('combo', {
    labels: ['A', 'B', 'C'],
    series: [
      { name: 'Cases', values: [10, 20, 30] },
      { name: 'Share', values: [0.2, 0.4, 0.6] },
    ],
  })
  expect(drawn.targets.filter((t) => t.axis === 'second').map((t) => t.value)).toEqual([0.2, 0.4, 0.6])
})

it('H15 picks the front dot and ignores the corners of its bounding square', () => {
  const { drawn } = look('scatter', {
    points: [
      { name: 'One', x: [2, 4], y: [3, 5] },
      { name: 'Two', x: [2], y: [3] },
    ],
  })
  const mark = drawn.targets.at(-1)
  if (mark === undefined) throw new Error('Missing dot')
  const { x, y, width, height } = mark.frame
  expect(chartTargetAt(drawn.targets, { x: x + width / 2, y: y + height / 2 })?.series).toBe(2)
  expect(chartTargetAt(drawn.targets, { x, y })).toBeUndefined()
})

it('H14 uses the painted sector and leaves the centre of a ring empty', () => {
  for (const kind of ['pie', 'doughnut'] as const) {
    const { drawn } = look(kind, { labels: ['A', 'B', 'C'], series: [{ name: 'Values', values: [1, 3, 0] }] })
    expect(drawn.targets).toHaveLength(2)
    const first = drawn.targets[0]
    if (first === undefined) throw new Error('Missing slice')
    const { x, y, width, height } = first.frame,
      centre = { x: x + width / 2, y: y + height / 2 }
    expect(chartTargetAt(drawn.targets, { x: centre.x + width * 0.3, y: centre.y - height * 0.3 })?.point).toBe(1)
    expect(chartTargetAt(drawn.targets, { x: centre.x - width * 0.3, y: centre.y + height * 0.3 })?.point).toBe(2)
    if (kind === 'doughnut') expect(chartTargetAt(drawn.targets, centre)).toBeUndefined()
  }
})

it('H14 measures clustered spacing in bar widths in either direction and reports it after reopen [cap:TC03]', () => {
  const data = {
    labels: ['A', 'B'],
    series: [
      { name: 'One', values: [10, 20] },
      { name: 'Two', values: [15, -5] },
    ],
  }
  for (const kind of ['column', 'bar'] as const) {
    for (const [gap, overlap] of [
      [125, -50],
      [0, 25],
      [500, 100],
      [50, -100],
    ] as const) {
      const { bars, chart } = look(kind, data, (shelf) => {
        change(setChartText, { legend: null })(shelf)
        change(setChartStyle, { gap, overlap })(shelf)
        change(setAxis, { axis: 'labels', backwards: kind === 'column' })(shelf)
      })
      expect(bars).toHaveLength(4)
      const positions = bars.map((b) => (kind === 'column' ? b.left : b.top)),
        [first = 0, next = 0, other = 0] = positions
      const thickness = bars.map((b) => (kind === 'column' ? b.right - b.left : b.bottom - b.top))[0] ?? 0
      expect(first).toBeGreaterThan(next)
      expect((first - other) / thickness).toBeCloseTo(1 - overlap / 100, 2)
      expect((other - next) / thickness).toBeCloseTo(1 + gap / 100, 2)
      expect
        .soft(chartSays(chart).notes)
        .toContain(`Clustered ${kind}s on the first axis · gap ${gap}% · overlap ${overlap}%`)
    }
  }
})
