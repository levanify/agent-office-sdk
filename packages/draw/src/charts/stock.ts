import { each, isRefusal, refuse, some, type NonEmpty, type Refusal } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { put } from './assembled.ts'
import { solidColour, withFill, type Colour } from './looks.ts'
import { stockSeries, type Wrong } from './chart.ts'
import { incomplete } from './area-blanks.ts'
import { stockNamed, type Axes, type Axis, type ChartSpec, type Data, type Group } from './chart-spec.ts'
import type { Name, RowLabels, StockKind, Value } from './chart-spec.ts'
import { stockAxes, showsDates } from './defaults.ts'
import { labelTextsOf, shownAt } from './formats-of-values.ts'
import type { CellBlock } from './has-charts.ts'
import { largest } from './largest.ts'
import { tableFrom, type SeriesIn } from './table-from-cells.ts'
import type { NewTable } from './new-data.ts'

type Role = 'open' | 'high' | 'low' | 'close'
const roles: Readonly<Record<StockKind, readonly Role[]>> = {
  candlestick: ['open', 'high', 'low', 'close'],
  high_low_close: ['high', 'low', 'close'],
}
const roleWords: Readonly<Record<Role, readonly string[]>> = {
  open: ['open', 'opening'],
  high: ['high', 'highest'],
  low: ['low', 'lowest'],
  close: ['close', 'closing'],
}

interface Named {
  readonly name?: Name | undefined
}
function roleSaid({ name }: Named, letters: boolean): Role | undefined {
  const text = (name?.text ?? '').trim().toLowerCase(),
    words = text.split(/[^a-z]+/),
    found = roles.candlestick.filter(
      (role) => roleWords[role].some((w) => words.includes(w)) || (letters && text === role.slice(0, 1)),
    )
  return found.length === 1 ? found[0] : undefined
}
export function stockDirection(kind: StockKind, block: CellBlock): SeriesIn | undefined {
  const ways = (['columns', 'rows'] as const).flatMap((way) => {
    const { data } = tableFrom(block, way),
      series = data.kind === 'table' ? data.series : []
    return isRefusal(inStockOrder(kind, series))
      ? []
      : [{ way, named: series.every((s) => roleSaid(s, true) !== undefined) }]
  })
  return (ways.find((w) => w.named) ?? ways[0])?.way
}
export function inStockOrder<S extends Named>(kind: StockKind, series: readonly S[]): NonEmpty<S> | Refusal<Wrong> {
  const wanted = roles[kind],
    bad = (why: string): Refusal<Wrong> => refuse('invalid', `${why}${stockSeries[kind]}`)
  if (series.length !== wanted.length)
    return bad(
      kind === 'high_low_close' && series.length === roles.candlestick.length
        ? 'Four series make a candlestick chart. '
        : '',
    )
  const byName = wanted.flatMap((role) => {
    const [one, ...more] = series.filter((s) => roleSaid(s, true) === role)
    return one === undefined || more.length > 0 ? [] : [one]
  })
  const wrong = series.find((s, i) => ![undefined, wanted[i]].includes(roleSaid(s, false)))
  if (byName.length < wanted.length && wrong !== undefined)
    return bad(`"${wrong.name?.text ?? ''}" stands where the ${wanted[series.indexOf(wrong)] ?? ''} belongs. `)
  return some(byName.length === wanted.length ? byName : series) ?? bad('')
}

const bounds = [
  ['high', 'below', 'low'],
  ['high', 'below', 'open'],
  ['high', 'below', 'close'],
  ['low', 'above', 'open'],
  ['low', 'above', 'close'],
] as const
interface Prices {
  readonly values: Data
}
const rowSaid = (labels: RowLabels, row: number, from1904: boolean): string => {
  const text = labels.kind === 'none' ? '' : labelTextsOf(labels, row, from1904)
  return `Row ${row + 1}${text === '' ? '' : ` (${text})`}`
}
function impossibleRow(
  kind: StockKind,
  labels: RowLabels,
  series: readonly Prices[],
  from1904: boolean,
): string | undefined {
  const priced = new Map(roles[kind].map((role, i) => [role, series[i]?.values])),
    count = largest(series.map((s) => s.values.values.length))
  for (let row = 0; row < count; row++)
    for (const [role, side, other] of bounds) {
      const one = priced.get(role),
        against = priced.get(other),
        a = one?.values[row],
        b = against?.values[row]
      if (one === undefined || against === undefined || typeof a !== 'number' || typeof b !== 'number') continue
      if (side === 'below' ? a < b : a > b)
        return `${rowSaid(labels, row, from1904)} has a ${role} of ${shownAt(one, row, from1904)}, ${side} its ${other} of ${shownAt(against, row, from1904)}`
    }
  return undefined
}

const isWhole = (v: Value): boolean => typeof v === 'number' && Number.isInteger(v)
const isoDate = /^\d{4}-\d{2}(-\d{2}([T ][\d:.]+)?)?$/
function outOfOrder(labels: RowLabels, from1904: boolean): string | undefined {
  const [level = []] = labels.levels,
    numbers = labels.kind === 'numbers' && showsDates(labels.format)
  if (!numbers && !(labels.kind === 'text' && level.every((v) => typeof v === 'string' && isoDate.test(v))))
    return undefined
  const sorts = numbers && labels.formats === undefined && level.every(isWhole),
    seen = new Map<Value, number>()
  let last: { readonly value: Value; readonly row: number } | undefined
  for (const [row, value] of level.entries()) {
    if (value === null || (numbers && typeof value !== 'number')) continue
    const twice = seen.get(value)
    if (twice !== undefined)
      return `${rowSaid(labels, row, from1904)} has the same date as row ${twice + 1}. Give each date one row`
    if (!sorts && last?.value !== undefined && last.value !== null && value < last.value)
      return `${rowSaid(labels, row, from1904)} comes before row ${last.row + 1} in time. Put the rows in the order of their dates`
    seen.set(value, row)
    last = { value, row }
  }
  return undefined
}
export function stockFault(
  kind: StockKind,
  labels: RowLabels,
  series: readonly Prices[],
  from1904: boolean,
): Refusal<Wrong> | undefined {
  const impossible = impossibleRow(kind, labels, series, from1904),
    fault =
      impossible === undefined
        ? outOfOrder(labels, from1904)
        : `${impossible}. The high is the largest number of its row, and the low the smallest`
  return fault === undefined ? undefined : refuse('invalid', fault)
}

export function stockKindOf({ plot }: Pick<ChartSpec, 'plot'>): StockKind | undefined {
  return plot.kind === 'axes' ? stockNamed(plot.groups[0].kind) : undefined
}
export function stockData(spec: ChartSpec, data: NewTable): NewTable | Refusal<Wrong> {
  const kind = stockKindOf(spec)
  if (kind === undefined) return data
  const series = data.series.some((s) => s.number !== undefined) ? data.series : inStockOrder(kind, data.series)
  if (isRefusal(series)) return series
  return stockFault(kind, data.labels, series, spec.from1904) ?? { ...data, series }
}

const valueIn = (kept: readonly Element[], name: string): string | undefined =>
  kept.find((e) => e.name === name)?.attributes['val']
export function stockLabels(axis: Axis, labels: RowLabels): Axis {
  const { x } = stockAxes(labels, undefined),
    ownWords = axis.kind === 'labels' && valueIn(axis.kept, 'c:auto') === '0'
  if (ownWords && outOfOrder({ ...labels, formats: labels.formats ?? [] }, false) === undefined) return axis
  if (axis.kind === x.kind)
    return {
      ...axis,
      kept: axis.kept.map((e) =>
        e.name === 'c:auto' || e.name === 'c:baseTimeUnit' ? (x.kept.find((k) => k.name === e.name) ?? e) : e,
      ),
    }
  return {
    ...x,
    side: axis.side,
    hidden: axis.hidden,
    backwards: axis.backwards,
    title: axis.title,
    grid: axis.grid,
    minorGrid: axis.minorGrid,
    look: axis.look,
    words: axis.words,
    crosses: axis.crosses,
    format: axis.format?.linked === false ? axis.format : x.format,
  }
}
export function stockAxesFrom(axes: Axes, labels: RowLabels, format: string | undefined): Axes {
  const { y } = axes
  return {
    x: stockLabels(axes.x, labels),
    y: {
      ...y,
      hidden: false,
      grid: y.grid ?? stockAxes(labels, format).y.grid,
      least: y.least === 0 ? undefined : y.least,
    },
  }
}

export function stockNotes(spec: ChartSpec, group: Group): readonly string[] {
  const { plot, from1904 } = spec,
    kind = stockNamed(group.kind)
  if (plot.kind !== 'axes' || kind === undefined) return []
  const { keys, labels } = plot.rows,
    short = keys.filter((_, row) => incomplete(group, row)).length,
    impossible = impossibleRow(kind, labels, group.series, from1904)
  return [
    ...(short === 0
      ? []
      : [
          `${short} ${short === 1 ? 'row lacks' : 'rows lack'} some of ${short === 1 ? 'its' : 'their'} numbers. Rows without a high or low are shown as gaps. A missing open or close leaves the range visible`,
        ]),
    ...(impossible === undefined ? [] : [`${impossible}. The chart draws the numbers as they are`]),
  ]
}
export function stockColours(group: Group, wanted: readonly Colour[]): Group {
  const now = coloursOf(group),
    isNow = (colour: Colour, i: number): boolean => JSON.stringify(colour) === JSON.stringify(now[i]?.colour),
    askedAgain = wanted.every(isNow),
    [first, second] = wanted.map((colour, i) => (isNow(colour, i) && !askedAgain ? undefined : colour))
  const painted = (e: Element, colour: Colour | undefined): Element =>
    colour === undefined ? e : put(e.name, e, withFill(child(e, 'c:spPr'), colour))
  if (group.kind === 'high_low_close') {
    const close = group.series.at(-1)
    return {
      ...group,
      series: each(group.series, (s) =>
        s === close ? { ...s, marker: painted(s.marker ?? element('c:marker'), first) } : s,
      ),
    }
  }
  return {
    ...group,
    kept: group.kept.map((e) =>
      e.name === 'c:upDownBars'
        ? put(
            e.name,
            put(e.name, e, painted(child(e, 'c:upBars') ?? element('c:upBars'), first)),
            painted(child(e, 'c:downBars') ?? element('c:downBars'), second),
          )
        : e,
    ),
  }
}
export interface StockColour {
  readonly says: string
  readonly colour: Colour
}
export function stockColoursIn(spec: ChartSpec): readonly StockColour[] | undefined {
  const kind = stockKindOf(spec),
    group = spec.plot.kind === 'axes' ? spec.plot.groups[0] : undefined
  return kind === undefined || group === undefined ? undefined : coloursOf(group)
}
function coloursOf(group: Group): readonly StockColour[] {
  if (group.kind === 'high_low_close') {
    const mark = solidColour(child(group.series.at(-1)?.marker, 'c:spPr'))
    return [{ says: 'Mark at the close', colour: mark ?? { theme: 'dark1' } }]
  }
  const bars = group.kept.find((e) => e.name === 'c:upDownBars'),
    fill = (name: string): Colour | undefined => solidColour(child(child(bars, name), 'c:spPr'))
  return [
    { says: 'Rising rows', colour: fill('c:upBars') ?? { theme: 'light1' } },
    { says: 'Falling rows', colour: fill('c:downBars') ?? { theme: 'dark1' } },
  ]
}
export function strangeStock(groups: readonly Element[]): string | undefined {
  const stock = groups.find((g) => g.name === 'c:stockChart')
  if (stock === undefined) return undefined
  if (groups.length > 1) return 'It is a stock chart together with its volume or another kind'
  const count = stock.children.filter((c) => typeof c !== 'string' && c.name === 'c:ser').length,
    has = (name: string): boolean => stock.children.some((c) => typeof c !== 'string' && c.name === name)
  return has('c:hiLowLines') && count === (has('c:upDownBars') ? 4 : 3)
    ? undefined
    : 'It is a stock chart that is neither a candlestick chart nor a high-low-close chart'
}
