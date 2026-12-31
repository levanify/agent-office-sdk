import { Result, Schema } from 'effect'
import { readAs, Address, Amount, ArtifactId, isRefusal, type LinkedRange } from '@office/core'
import { attribute, child, childrenOf, element, elementsOf, textOf, writeXml, type Element } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { beforeAll, describe, expect, it } from 'vitest'
import { ChartShelf, shelfContext } from '../changing/chart-shelf.ts'
import { addChart } from '../edits/chart/add-chart.ts'
import { addSeries } from '../edits/chart/add-series.ts'
import { moveSeries } from '../edits/chart/move-series.ts'
import { putChartBack } from '../edits/chart/put-chart-back.ts'
import { removeSeries } from '../edits/chart/remove-series.ts'
import { setChartData } from '../edits/chart/set-chart-data.ts'
import { setChartStyle } from '../edits/chart/set-chart-style.ts'
import { setSeries } from '../edits/chart/set-series.ts'
import { loadFonts, type FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { faultsIn } from './chart-faults.ts'
import { openChart, type ChartFiles } from './chart-files.ts'
import { chartSays } from './chart-says.ts'
import { drawChart } from './draw-chart.ts'
import { plainTheme } from './theme-colours.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL(`../../fonts/${file}`, import.meta.url)))
})
interface Preparing {
  readonly prepare: typeof setSeries.prepare
}
const days = ['Mon', 'Tue', 'Wed'],
  open = { name: 'Open', values: [100, 108, 104] },
  high = { name: 'High', values: [110, 109, 107] },
  low = { name: 'Low', values: [98, 101, 102] },
  close = { name: 'Close', values: [108, 103, 104] },
  four = { labels: days, series: [open, high, low, close] },
  three = { labels: days, series: [high, low, close] }
const dataOf = (kind: string): object => (kind === 'candlestick' ? four : three)
function started(kind: string, data: unknown): { readonly shelf: ChartShelf; readonly refused: string | undefined } {
  const shelf = new ChartShelf('deck'),
    input = readAs(addChart.input, { on: 'page', kind, data })
  expect(Result.isSuccess(input), `${kind} is a kind of chart`).toBe(true)
  const ready = addChart.prepare(
    shelf,
    Result.getOrUndefined(input) ?? { on: 'page', kind: 'line', data: {} },
    shelfContext(),
  )
  if (isRefusal(ready)) return { shelf, refused: ready.message }
  ready.run(shelf)
  return { shelf, refused: undefined }
}
function made(kind: string, data: unknown = dataOf(kind)): ChartShelf {
  const { shelf, refused } = started(kind, data)
  expect(refused).toBeUndefined()
  return shelf
}
function filesOf(shelf: ChartShelf): ChartFiles {
  const files = shelf.charts.files(shelf.names[0] ?? '')
  if (files === undefined) throw new Error('The chart is missing')
  return files
}
const xmlOf = (shelf: ChartShelf): Element => filesOf(shelf).xml
const plotArea = (xml: Element): Element | undefined => child(child(xml, 'c:chart'), 'c:plotArea')
const stockIn = (xml: Element): Element | undefined => child(plotArea(xml), 'c:stockChart')
const saysOf = (xml: Element) => {
  const read = openChart({ xml })
  return read.kind === 'kept' ? { kind: read.why, rows: [], columns: [], notes: [] } : chartSays(read.chart)
}
function run(shelf: ChartShelf, edit: Preparing, input: object): string | undefined {
  const ready = edit.prepare(shelf, { chart: shelf.names[0], ...input }, shelfContext())
  if (isRefusal(ready)) return ready.message
  ready.run(shelf)
  return undefined
}
const within = (e: Element, name: string, change: (found: Element) => Element): Element =>
  e.name === name
    ? change(e)
    : { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : within(c, name, change))) }
const flat = (list: readonly Instruction[]): readonly Instruction[] =>
  list.flatMap((one) => (one.kind === 'clip' || one.kind === 'group' ? flat(one.inside) : [one]))
interface Body {
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
  readonly colour: string
}
const boxed = /^M([\d.-]+) ([\d.-]+)H([\d.-]+)V([\d.-]+)H[\d.-]+Z$/,
  upright = /^M([\d.-]+) ([\d.-]+)V([\d.-]+)$/,
  level = /^M([\d.-]+) ([\d.-]+)H([\d.-]+)$/
const found = (shape: RegExp, path: string): readonly number[] => shape.exec(path)?.slice(1).map(Number) ?? []
function drawn(xml: Element) {
  const read = openChart({ xml })
  if (read.kind === 'kept') throw new Error(read.why)
  const { instructions, notExact, targets } = drawChart(
      read.chart,
      { x: 0, y: 0, width: 480, height: 360 },
      fonts,
      plainTheme(),
    ),
    all = flat(instructions)
  return {
    notExact,
    targets,
    texts: all.flatMap((one) => (one.kind === 'glyphs' ? [one.text] : [])),
    wicks: all.flatMap((one) => {
      const [x = 0, from = 0, to = 0] = one.kind === 'path' ? found(upright, one.path) : []
      return x === 0 ? [] : [{ x, top: Math.min(from, to), bottom: Math.max(from, to) }]
    }),
    levels: all.flatMap((one) => {
      const [left = 0, y = 0, right = 0] = one.kind === 'path' ? found(level, one.path) : []
      return left === 0 || right - left > 200 ? [] : [{ left, right, y }]
    }),
    bodies: all.flatMap((one): readonly Body[] => {
      const [a = 0, b = 0, c = 0, d = 0] = one.kind === 'path' ? found(boxed, one.path) : []
      return a === 0 || Math.abs(c - a) > 200 || one.kind !== 'path' || one.fill?.kind !== 'solid'
        ? []
        : [
            {
              left: Math.min(a, c),
              right: Math.max(a, c),
              top: Math.min(b, d),
              bottom: Math.max(b, d),
              colour: one.fill.colour,
            },
          ]
    }),
  }
}
const linkedColumn = (address: string, values: readonly number[]): LinkedRange => ({
  artifact: Schema.decodeUnknownSync(ArtifactId)('a_1'),
  address: Schema.decodeUnknownSync(Address)(address),
  revision: 1,
  mark: 'one',
  format: undefined,
  rows: values.map((value) => [{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(value) }]),
  shown: values.map((value) => [String(value)]),
  old: false,
})
const names = (group: Element | undefined): readonly string[] =>
  childrenOf(group, 'c:ser').map((s) => textOf(child(child(child(s, 'c:tx'), 'c:strRef'), 'c:strCache')).trim())

describe('stock charts', () => {
  it.each([
    ['candlestick', ['Open', 'High', 'Low', 'Close'], ['c:hiLowLines', 'c:upDownBars']],
    ['high_low_close', ['High', 'Low', 'Close'], ['c:hiLowLines']],
  ])(
    'H14 makes a %s chart as a stock chart that Office knows, and reads it back [cap:SH-55]',
    (kind, series, parts) => {
      const files = filesOf(made(kind)),
        group = stockIn(files.xml)
      expect(names(group)).toEqual(series)
      expect(
        elementsOf(group ?? element('none'))
          .map((e) => e.name)
          .filter((name) => name !== 'c:ser' && name !== 'c:axId'),
      ).toEqual(parts)
      expect(childrenOf(group, 'c:axId')).toHaveLength(2)
      expect(faultsIn(files, true)).toEqual([])
      expect(saysOf(files.xml)).toMatchObject({ kind: kind.replaceAll('_', ' '), columns: ['Label', ...series] })
    },
  )
  it('H14 gives open, high, low and close their places by name, whatever order they come in [cap:SH-55]', () => {
    const shelf = made('candlestick', { labels: days, series: [close, low, open, high] })
    expect(names(stockIn(xmlOf(shelf)))).toEqual(['Open', 'High', 'Low', 'Close'])
    expect(saysOf(xmlOf(shelf)).rows[0]).toEqual(['Mon', '100', '110', '98', '108'])
    expect(run(shelf, setChartData, { data: { labels: days, series: [low, close, high, open] } })).toBeUndefined()
    expect(names(stockIn(xmlOf(shelf)))).toEqual(['Open', 'High', 'Low', 'Close'])
    expect(started('candlestick', { labels: days, series: [high, open, low, low] }).refused).toContain('High')
  })
  it('H14 draws a wick from high to low, a body from open to close, and rising and falling days apart [cap:SH-55]', () => {
    const { wicks, bodies, levels, texts, notExact, targets } = drawn(xmlOf(made('candlestick'))),
      [monday, tuesday, wednesday] = wicks,
      [rise, fall] = bodies,
      perUnit = ((monday?.bottom ?? 0) - (monday?.top ?? 0)) / 12
    expect(notExact).toEqual([])
    expect([wicks.length, bodies.length]).toEqual([3, 2])
    expect((rise?.bottom ?? 0) - (rise?.top ?? 0)).toBeCloseTo(8 * perUnit, 3)
    expect((rise?.top ?? 0) - (monday?.top ?? 0)).toBeCloseTo(2 * perUnit, 3)
    expect((fall?.bottom ?? 0) - (fall?.top ?? 0)).toBeCloseTo(5 * perUnit, 3)
    expect((fall?.top ?? 0) - (tuesday?.top ?? 0)).toBeCloseTo(perUnit, 3)
    expect(((rise?.left ?? 0) + (rise?.right ?? 0)) / 2).toBeCloseTo(monday?.x ?? 0, 3)
    expect(rise?.colour).not.toBe(fall?.colour)
    const still = levels.filter((l) => Math.abs((l.left + l.right) / 2 - (wednesday?.x ?? 0)) < 0.01)
    expect(still.map((l) => l.y - (wednesday?.top ?? 0))).toEqual([expect.closeTo(3 * perUnit, 3)])
    expect(texts).not.toContain('0')
    expect(targets).toHaveLength(12)
  })
  it('H14 draws a high-low-close day as a line with one mark at the close [cap:SH-55]', () => {
    const { wicks, bodies, notExact } = drawn(xmlOf(made('high_low_close'))),
      [monday] = wicks,
      [mark] = bodies,
      perUnit = ((monday?.bottom ?? 0) - (monday?.top ?? 0)) / 12
    expect(notExact).toEqual([])
    expect([wicks.length, bodies.length]).toEqual([3, 3])
    expect(((mark?.top ?? 0) + (mark?.bottom ?? 0)) / 2 - (monday?.top ?? 0)).toBeCloseTo(2 * perUnit, 3)
  })
  it.each([
    ['a high below the low', { high: 97 }],
    ['a high below the open', { high: 107 }],
    ['a low above the close', { low: 104 }],
  ])('H01 refuses %s and names the row [cap:SH-55]', (_, wrong) => {
    const at = (values: readonly number[], next: number | undefined): readonly number[] =>
        values.map((v, i) => (i === 1 ? (next ?? v) : v)),
      data = {
        labels: days,
        series: [
          open,
          { ...high, values: at(high.values, 'high' in wrong ? wrong.high : undefined) },
          { ...low, values: at(low.values, 'low' in wrong ? wrong.low : undefined) },
          close,
        ],
      }
    expect(started('candlestick', data).refused).toMatch(/^Row 2 \(Tue\)/)
    const shelf = made('candlestick'),
      before = writeXml(xmlOf(shelf), false)
    expect(run(shelf, setChartData, { data })).toMatch(/^Row 2 \(Tue\)/)
    expect(writeXml(xmlOf(shelf), false)).toBe(before)
    expect(run(made('line', data), setSeries, { series: 'all', kind: 'candlestick' })).toMatch(/^Row 2 \(Tue\)/)
  })
  it('H15 puts trading days in the order of their dates, and refuses a day that is there twice [cap:SH-55]', () => {
    const dated = (labels: readonly (number | string)[]): object => ({ ...four, labels, labelFormat: 'd mmm yyyy' }),
      { wicks } = drawn(xmlOf(made('candlestick', dated([46_029, 46_028, 46_027])))),
      heights = wicks.toSorted((a, b) => a.x - b.x).map((w) => Math.round(w.bottom - w.top))
    expect(heights).toHaveLength(3)
    expect((heights[2] ?? 0) / (heights[0] ?? 1)).toBeCloseTo(12 / 5, 1)
    expect(started('candlestick', dated([46_027, 46_028, 46_028])).refused).toMatch(/^Row 3 \(6 Jan 2026\)/)
    expect(started('candlestick', { ...four, labels: ['2026-01-07', '2026-01-05', '2026-01-06'] }).refused).toMatch(
      /^Row 2 \(2026-01-05\)/,
    )
  })
  it('H01 leaves a day without all of its numbers as a gap, and says so [cap:SH-55]', () => {
    const xml = xmlOf(
        made('candlestick', { labels: days, series: [open, high, { ...low, values: [98, null, 102] }, close] }),
      ),
      { wicks, bodies, targets } = drawn(xml)
    expect([wicks.length, bodies.length, targets.length]).toEqual([2, 1, 8])
    expect(saysOf(xml).notes.join(' ')).toContain('1 row lacks some of its numbers')
  })
  it('H04 keeps the series of a stock chart whole and in order [cap:SH-55]', () => {
    const shelf = made('candlestick'),
      before = writeXml(xmlOf(shelf), false),
      more = { data: { series: [{ name: 'Volume', values: [1, 2, 3] }] } }
    for (const refused of [
      run(shelf, addSeries, more),
      run(shelf, addSeries, { ...more, kind: 'column', axis: 'second' }),
      run(shelf, addSeries, { straight: { at: 100 } }),
      run(shelf, removeSeries, { series: 'Open' }),
      run(shelf, moveSeries, { series: 'Close', to: 1 }),
      run(shelf, setSeries, { series: 'Close', kind: 'line' }),
      run(shelf, setSeries, { series: 'Close', axis: 'second' }),
      run(shelf, setSeries, { series: 'Close', colour: '#C00000' }),
      run(shelf, setSeries, { series: 'all', kind: 'high_low_close' }),
      run(made('column', three), setSeries, { series: 'all', kind: 'candlestick' }),
      started('high_low_close', four).refused,
    ])
      expect(refused).toMatch(/stock|candlestick|high-low-close|straight line/)
    expect(writeXml(xmlOf(shelf), false)).toBe(before)
  })
  it.each(['column', 'line', 'pie'])(
    'H04 turns a %s chart into candles and back with the same numbers and colours [cap:SH-55]',
    (kind) => {
      const shelf = made(kind, four),
        looks = (): readonly (string | undefined)[] =>
          childrenOf(elementsOf(plotArea(xmlOf(shelf)) ?? element('none'))[1], 'c:ser').map((s) => {
            const look = child(s, 'c:spPr')
            return look === undefined ? undefined : writeXml(look, false)
          }),
        before = { rows: saysOf(xmlOf(shelf)).rows, looks: looks() }
      expect(run(shelf, setSeries, { series: 'all', kind: 'candlestick' })).toBeUndefined()
      expect(saysOf(xmlOf(shelf))).toMatchObject({ kind: 'candlestick', rows: before.rows })
      expect(drawn(xmlOf(shelf)).texts).not.toContain('0')
      expect(faultsIn(filesOf(shelf), true)).toEqual([])
      expect(run(shelf, setSeries, { series: 'all', kind })).toBeUndefined()
      expect(saysOf(xmlOf(shelf))).toMatchObject({ kind, rows: before.rows })
      expect(looks()).toEqual(before.looks)
    },
  )
  it('H04 keeps what Office says about the look of a stock chart through a change of its numbers [cap:SH-55]', () => {
    const shelf = made('candlestick'),
      paint = (colour: string): Element =>
        element('c:spPr', {}, [element('a:solidFill', {}, [element('a:srgbClr', { val: colour })])]),
      own = [
        element('c:dropLines'),
        element('c:hiLowLines', {}, [element('c:spPr', {}, [element('a:ln', { w: 25_400 })])]),
        element('c:upDownBars', {}, [
          element('c:gapWidth', { val: 40 }),
          element('c:upBars', {}, [paint('00B050')]),
          element('c:downBars', {}, [paint('C00000')]),
        ]),
      ],
      styled = within(xmlOf(shelf), 'c:stockChart', (group) => ({
        ...group,
        children: [...childrenOf(group, 'c:ser'), ...own, ...childrenOf(group, 'c:axId')],
      })),
      name = shelf.names[0] ?? ''
    shelf.charts.put(name, { ...filesOf(shelf), xml: styled })
    expect(drawn(xmlOf(shelf)).bodies.map((b) => b.colour)).toEqual(['#00B050', '#C00000'])
    const next = { ...four, series: [open, high, low, { ...close, values: [109, 103, 104] }] }
    expect(run(shelf, setChartData, { data: next })).toBeUndefined()
    expect(saysOf(xmlOf(shelf)).rows[0]).toEqual(['Mon', '100', '110', '98', '109'])
    const text = writeXml(xmlOf(shelf), false)
    for (const part of own) expect(text).toContain(writeXml(part, false))
  })
  it('H09 leaves a stock chart with its volume as it is, and says why [cap:SH-55]', () => {
    const xml = xmlOf(made('candlestick')),
      volume = within(xml, 'c:plotArea', (area) => ({
        ...area,
        children: elementsOf(area).flatMap((e) =>
          e.name === 'c:stockChart'
            ? [
                element('c:barChart', {}, [
                  element('c:barDir', { val: 'col' }),
                  ...childrenOf(e, 'c:ser').slice(0, 1),
                  ...childrenOf(e, 'c:axId'),
                ]),
                e,
              ]
            : [e],
        ),
      }))
    expect(saysOf(volume).kind).toContain('volume')
  })
  it('H01 opens a stock chart whose cells hold an impossible day, and says which day [cap:SH-55]', () => {
    const xml = within(xmlOf(made('candlestick')), 'c:v', (v) => (textOf(v) === '109' ? { ...v, children: ['90'] } : v))
    expect(saysOf(xml).notes.join(' ')).toContain('Row 2 (Tue)')
  })
  it('H04 colours rising and falling days, and takes a change back [cap:SH-55]', () => {
    const shelf = made('candlestick'),
      before = writeXml(xmlOf(shelf), false),
      ready = setChartStyle.prepare(
        shelf,
        { chart: shelf.names[0] ?? '', colours: ['#00B050', '#C00000'] },
        shelfContext(),
      ),
      done = isRefusal(ready) ? ready : ready.run(shelf)
    expect(drawn(xmlOf(shelf)).bodies.map((b) => b.colour)).toEqual(['#00B050', '#C00000'])
    expect(attribute(child(child(stockIn(xmlOf(shelf)), 'c:upDownBars'), 'c:gapWidth'), 'val')).toBe('150')
    const back = isRefusal(done) ? done : putChartBack.confirm(shelf, done.recorded)
    if (!isRefusal(back)) back.run(shelf)
    expect(writeXml(xmlOf(shelf), false)).toBe(before)
  })
  it('H15 follows new dates without losing a day, and keeps an axis of words that leaves weekends out [cap:SH-55]', () => {
    const dated = (labels: readonly number[]): object => ({ ...four, labels, labelFormat: 'd mmm yyyy' }),
      shelf = made('candlestick', dated([46_023, 46_054, 46_082]))
    expect(run(shelf, setChartData, { data: dated([46_027, 46_028, 46_029]) })).toBeUndefined()
    expect(new Set(drawn(xmlOf(shelf)).wicks.map((w) => Math.round(w.x))).size).toBe(3)
    const words = made('candlestick')
    expect(run(words, setChartData, { data: dated([46_024, 46_027, 46_028]) })).toBeUndefined()
    const [a = 0, b = 0, c = 0] = drawn(xmlOf(words)).wicks.map((w) => w.x)
    expect(b - a).toBeCloseTo(c - b, 3)
  })
  it('H12 ties each linked column to the price that it holds, whatever order they come in [cap:SH-55]', () => {
    const shelf = made('candlestick', {
        labels: days,
        series: four.series.map((s, i) => ({ ...s, name: `Price ${i + 1}` })),
      }),
      columns = new Map(four.series.map((s) => [`Prices!${s.name}`, s.values])),
      ready = setChartData.prepare(
        shelf,
        {
          chart: shelf.names[0] ?? '',
          data: {
            artifact: 'a_1',
            labels: days,
            series: [close, low, open, high].map(({ name }) => ({ name, values: `Prices!${name}` })),
          },
        },
        shelfContext((_, address) => linkedColumn(address, columns.get(address) ?? [])),
      )
    if (!isRefusal(ready)) ready.run(shelf)
    expect(isRefusal(ready) ? ready.message : '').toBe('')
    expect(saysOf(xmlOf(shelf)).rows[0]).toEqual(['Mon', '100', '110', '98', '108'])
    const fed = shelf.margin.links.map((link) => [link.address, link.feeds?.series[0]])
    expect(new Map(fed.map(([address, number]) => [address, number]))).toEqual(
      new Map([
        ['Prices!Open', 0],
        ['Prices!High', 1],
        ['Prices!Low', 2],
        ['Prices!Close', 3],
      ]),
    )
  })
})
