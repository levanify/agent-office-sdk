import { movedErrors } from './series-analysis.ts'
import { movedGroups } from './block-marks.ts'
import { each, isRefusal, refuse, some, type NonEmpty, type Refusal } from '@office/core'
import { drawnAs, isRound, linesOf, type Chart, type Wrong } from './chart.ts'
import type {
  Axes,
  Axis,
  ChartSpec,
  Data,
  Dots,
  Finance,
  Group,
  Line,
  Plot,
  RowLabels,
  Rows,
  Source,
} from './chart-spec.ts'
import { datesIn, radarAxes, usualAxes, type House } from './defaults.ts'
import { countFrom } from './finance-chart.ts'
import { givenTo, ownFinance, type OwnFinance } from './finance-data.ts'
import { gaugeGiven } from './gauge-values.ts'
import { axesAfter, derivedNumbers, givenLines, movedData, readsPosition, regrouped, settled } from './derived.ts'
import { fromZero, withPlot } from './from-zero.ts'
import { financeAgain } from './change-finance.ts'
import { withFollowedFormats } from './followed-formats.ts'
import { cameFrom, keptFormat, keptLabels, labelsAfter, pointPlacement, rowPlacement } from './chart-row-changes.ts'
import { closeMarked, newDots, newLine } from './new-series.ts'
import { stockData, stockKindOf, stockLabels } from './stock.ts'
import { checkedData, keptKeys, type NewData, type NewDots, type NewSeries, type NewTable } from './new-data.ts'
import { largest } from './largest.ts'

const lower = (text: string | undefined): string | undefined => text?.trim().toLowerCase()
export function matched<S extends Line | Dots>(
  before: readonly S[],
  next: readonly { readonly number?: number | undefined; readonly name?: { readonly text: string } | undefined }[],
  byMember = false,
): readonly (S | undefined)[] {
  const left = new Set(before),
    found = next.map((n): S | undefined => {
      const name = lower(n.name?.text),
        same =
          n.number !== undefined
            ? before.find((s) => s.number === n.number)
            : name === undefined
              ? undefined
              : before.find((s) => left.has(s) && lower(s.name?.text) === name)
      if (same !== undefined) left.delete(same)
      return same
    })
  if (byMember) return found
  return found.map((f, i) => {
    const there = before[i]
    if (f !== undefined || there === undefined || !left.has(there)) return f
    left.delete(there)
    return there
  })
}
export const ownTable = (source: Source): Source =>
  source.kind === 'table' ? source : { kind: 'table', sheet: 'Sheet1', row: 1, column: 1 }
export function xAxisFor(axis: Axis, labels: RowLabels, axes: () => Axes): Axis {
  if (axis.kind !== 'dates' || datesIn(labels)) return axis
  return {
    ...axis,
    kind: 'labels',
    least: undefined,
    most: undefined,
    every: undefined,
    minorEvery: undefined,
    kept: axes().x.kept,
  }
}

interface Merged {
  readonly lines: readonly Line[]
  readonly rows: Rows
  readonly nextRow: number
  readonly added: ReadonlySet<number>
  readonly nextSeries: number
}
function merged(spec: ChartSpec, rows: Rows, lines: readonly Line[], data: NewTable): Merged | Refusal<Wrong> {
  const { keys, next, count } = rowPlacement(rows, data, spec.nextRow)
  const members =
    data.byMember && data.keys !== undefined ? keptKeys(rows, data.labels, count, spec.nextRow).keys : keys
  const held = pointPlacement(members, keys)
  const from = cameFrom(rows.keys, members),
    after: Rows = { keys, labels: keptLabels(data.labels, rows.labels, from) },
    counter = countFrom(spec.nextSeries),
    added = new Set<number>(),
    pairs = matched(lines, data.series, data.byMember),
    out: Line[] = []
  for (const [i, s] of data.series.entries()) {
    const old = pairs[i]
    if (old === undefined) {
      const line = newLine(s, counter.take(), 'column')
      added.add(line.number)
      out.push(line)
      continue
    }
    const labels = labelsAfter(old, rows, { ...after, keys: members })
    if (labels === 'moves')
      return refuse(
        'unknown_content',
        `The labels of ${old.name?.text ?? 'a series'} come from cells beside the old data. Give the new labels with "labelTexts", or remove them first`,
      )
    out.push({
      ...old,
      kept: movedErrors(old.kept, from),
      name: s.name ?? old.name,
      values: keptFormat(s.values, old.values, from),
      points: held(old.points),
      groups: movedGroups(old.groups, (own) => held(own.map((key) => ({ key }))).map(({ key }) => key)),
      labels: labels === undefined ? undefined : { ...labels, points: held(labels.points) },
      ownLabels: undefined,
    })
  }
  return { lines: out, rows: after, nextRow: next, added, nextSeries: counter.next() }
}
const levelled = (data: Data, count: number): Data => ({
  ...data,
  from: undefined,
  formats: undefined,
  values: Array.from({ length: count }, () => data.values.find((v) => v !== null) ?? null),
})
function grouped(
  spec: ChartSpec,
  plot: Extract<Plot, { readonly kind: 'axes' }>,
  all: Merged,
): NonEmpty<Group> | undefined {
  const derived = derivedNumbers(spec),
    home = new Map(plot.groups.flatMap((g, i) => g.series.map((s): readonly [number, number] => [s.number, i]))),
    usual = plot.groups.findIndex((g) => g.series.some((s) => !derived.has(s.number)))
  let last = Math.max(0, usual)
  const place = all.lines.map((line): readonly [number, Line] => {
    const at = home.get(line.number)
    if (at !== undefined) {
      if (plot.groups[at]?.on === 'first') last = at
      return [at, line]
    }
    const group = plot.groups[last],
      like = group?.series.find((s) => !derived.has(s.number)),
      fresh = newLine(line, line.number, group === undefined ? 'column' : drawnAs(group))
    return [
      last,
      {
        ...fresh,
        values: line.values,
        labels: like?.labels === undefined ? undefined : { ...like.labels, points: [], cells: undefined },
      },
    ]
  })
  return regrouped(
    plot.groups.map((group, i) => ({
      group,
      series: [
        ...place.filter(([at]) => at === i).map(([, line]) => line),
        ...group.series
          .filter((s) => derived.has(s.number))
          .map((s) => ({
            ...s,
            values: spec.straights.some((x) => x.series === s.number)
              ? levelled(s.values, all.rows.keys.length)
              : movedData(s.values, plot.rows.keys, all.rows.keys),
          })),
      ],
    })),
  )
}

export function withData(chart: Chart, raw: NewData, house: House, source: Source): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    held = readsPosition(spec),
    data = checkedData(raw)
  if (isRefusal(data)) return data
  if (held !== undefined)
    return refuse(
      'unknown_content',
      `This chart has ${held}. They would go on reading the old cells, so remove them first, or make a new chart`,
    )
  if (plot.kind === 'dots') {
    if (data.kind !== 'dots') return refuse('not_that_kind', 'A scatter chart needs x and y for each series')
    return dotsWithData(spec, plot, data.series, house, source)
  }
  if (data.kind === 'dots')
    return refuse('not_that_kind', 'This kind needs labels and values, not x and y. Change its kind to scatter first')
  const arranged = stockData(spec, data)
  if (isRefusal(arranged)) return arranged
  const { finance } = spec
  const own = ownFinance(finance)
  if (own !== undefined) {
    const fault = own.kind === 'gauge' ? gaugeGiven(data.series) : undefined
    if (fault !== undefined) return fault
    const made = financeAgain(spec, own, financeFrom(data, plot.rows, spec, own), house, source)
    return own.kind === 'bridge' ? withPlot(made, (after) => fromZero(after, plot)) : made
  }
  const all = merged(spec, plot.rows, givenLines(spec), arranged)
  if (isRefusal(all)) return all
  const base = { ...spec, source, nextSeries: all.nextSeries, nextRow: all.nextRow },
    first = some(all.lines)
  if (first === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  if (plot.kind === 'pie' || plot.kind === 'rings') {
    if (first.some((l) => l.values.values.some((v) => typeof v === 'number' && v < 0)) && plot.kind === 'pie')
      return refuse('not_that_kind', 'A pie cannot show a value below zero')
    const lines = each(first, (l) =>
        all.added.has(l.number)
          ? {
              ...newLine(l, l.number, plot.kind),
              values: l.values,
              labels:
                linesOf(spec)[0]?.labels === undefined
                  ? undefined
                  : { ...linesOf(spec)[0]?.labels, ...plainPoints(linesOf(spec)[0]) },
            }
          : l,
      ),
      [shown, ...notShown] = lines
    return settled({
      ...base,
      plot:
        plot.kind === 'pie' ? { ...plot, rows: all.rows, shown, notShown } : { ...plot, rows: all.rows, series: lines },
    })
  }
  if (plot.kind === 'blocks') return settled({ ...base, plot: { ...plot, rows: all.rows, series: first } })
  const placed = grouped(spec, plot, all),
    stock = stockKindOf(spec),
    groups =
      placed !== undefined && stock === 'high_low_close' && all.added.size > 0
        ? each(placed, (g) => ({ ...g, series: closeMarked(g.series) }))
        : placed
  if (groups === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  const axes = axesAfter(plot, groups),
    usual = (): Axes =>
      groups.some(isRound)
        ? radarAxes(all.rows.labels, undefined)
        : usualAxes(
            all.rows.labels,
            undefined,
            groups.some((g) => g.kind === 'bar'),
            true,
          )
  const labelled = ({ x, y }: Axes): Axes => ({
    x: stock === undefined ? xAxisFor(x, all.rows.labels, usual) : stockLabels(x, all.rows.labels),
    y,
  })
  const growth: Finance | undefined = finance?.kind === 'growth' ? ends(finance, plot.rows, all.rows) : finance
  return withPlot(
    settled(
      withFollowedFormats(spec, {
        ...base,
        finance: growth,
        plot: {
          kind: 'axes',
          rows: all.rows,
          groups,
          first: labelled(axes.first),
          second: axes.second === undefined ? undefined : labelled(axes.second),
        },
      }),
    ),
    (made) => fromZero(made, plot),
  )
}
const plainPoints = (line: Line | undefined): NonNullable<Line['labels']> => ({
  gone: line?.labels?.gone ?? false,
  shows: line?.labels?.shows ?? [],
  place: line?.labels?.place,
  points: [],
  cells: undefined,
  kept: line?.labels?.kept ?? [],
})
export function ends(finance: Extract<Finance, { readonly kind: 'growth' }>, before: Rows, after: Rows): Finance {
  const first = finance.fromRow === before.keys[0] ? after.keys[0] : finance.fromRow,
    last = finance.toRow === before.keys.at(-1) ? after.keys.at(-1) : finance.toRow
  return {
    ...finance,
    fromRow: first !== undefined && after.keys.includes(first) ? first : (after.keys[0] ?? 0),
    toRow: last !== undefined && after.keys.includes(last) ? last : (after.keys.at(-1) ?? 0),
  }
}
function financeFrom(
  data: NewTable,
  rows: Rows,
  spec: ChartSpec,
  finance: OwnFinance,
): NewTable & { readonly keys: readonly number[]; readonly nextRow: number } {
  const { keys, next } = rowPlacement(rows, data, spec.nextRow),
    from = cameFrom(rows.keys, keys),
    old = givenTo(finance)
  return {
    ...data,
    labels: keptLabels(data.labels, rows.labels, from),
    keys,
    nextRow: next,
    series: data.series.map((s, i): NewSeries => ({ ...s, values: keptFormat(s.values, old?.[i]?.data, from) })),
  }
}

function dotsWithData(
  spec: ChartSpec,
  plot: Extract<Plot, { readonly kind: 'dots' }>,
  series: readonly NewDots[],
  house: House,
  source: Source,
): Chart | Refusal<Wrong> {
  const counter = countFrom(spec.nextSeries),
    pairs = matched(plot.series, series),
    out: Dots[] = []
  let nextRow = spec.nextRow
  for (const [i, s] of series.entries()) {
    const old = pairs[i]
    if (plot.sized !== (s.size !== undefined))
      return refuse(
        'needs_data',
        plot.sized
          ? 'A bubble chart needs a size for each point'
          : 'A scatter chart has no sizes. Change its kind to bubble first',
      )
    if (old === undefined) {
      out.push(newDots(s, counter.take(), plot.sized, house.size - 1))
      continue
    }
    const count = s.y.values.length,
      { keys, next } = dotKeys(old, s, count, Math.max(nextRow, old.keys.length)),
      texts = s.texts,
      from = cameFrom(old.keys, keys)
    const cells = old.labels?.cells,
      at = new Map(old.keys.map((key, n) => [key, n]))
    if (cells?.from !== undefined && texts === undefined && count !== old.keys.length)
      return refuse(
        'unknown_content',
        `The labels of ${old.name?.text ?? 'a series'} come from cells beside the old data. Give the new ones as "texts"`,
      )
    nextRow = Math.max(nextRow, next)
    const labels =
      old.labels === undefined
        ? texts === undefined
          ? undefined
          : newDots(s, old.number, plot.sized, house.size - 1).labels
        : texts !== undefined
          ? { ...old.labels, cells: texts }
          : cells === undefined
            ? old.labels
            : {
                ...old.labels,
                cells: { from: cells.from, texts: keys.map((key) => cells.texts[at.get(key) ?? -1] ?? null) },
              }
    out.push({
      ...old,
      kept: movedErrors(old.kept, from),
      name: s.name ?? old.name,
      keys,
      x: keptFormat(s.x, old.x, from),
      y: keptFormat(s.y, old.y, from),
      size: s.size === undefined ? undefined : keptFormat(s.size, old.size, from),
      labels,
    })
  }
  const all = some(out)
  return all === undefined
    ? refuse('no_numbers', 'A chart needs at least one series')
    : settled({
        ...spec,
        source,
        nextSeries: counter.next(),
        nextRow: largest(
          all.flatMap((s) => s.keys.map((k) => k + 1)),
          nextRow,
        ),
        plot: { ...plot, series: all },
      })
}
function dotKeys(
  old: Dots,
  s: NewDots,
  count: number,
  next: number,
): { readonly keys: readonly number[]; readonly next: number } {
  if (s.keys !== undefined)
    return {
      keys: s.keys,
      next: largest(
        s.keys.map((key) => key + 1),
        next,
      ),
    }
  const named = old.labels?.cells?.texts,
    labels = (texts: readonly (string | null)[] | undefined, data: Data): RowLabels => ({
      kind: 'text',
      levels: texts === undefined ? [data.values.map((v) => (v === null ? null : String(v)))] : [texts],
    })
  const before = named !== undefined && s.texts !== undefined ? labels(named, old.x) : labels(undefined, old.x),
    after = named !== undefined && s.texts !== undefined ? labels(s.texts.texts, s.x) : labels(undefined, s.x)
  const kept = keptKeys({ keys: old.keys, labels: before }, after, count, next)
  return kept.keys.every((k) => k >= next) && count === old.keys.length ? { keys: old.keys, next } : kept
}
