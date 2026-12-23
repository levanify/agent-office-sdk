import { each, isRefusal, refuse, some, type Refusal } from '@office/core'
import { drawnAs, ruleOf, seriesOf, standAlone, stockSeries, type Chart, type Wrong } from './chart.ts'
import {
  groupKinds,
  stockNamed,
  type ChartSpec,
  type Dots,
  type Group,
  type GroupKind,
  type Line,
  type Plot,
  type Source,
  type Stack,
} from './chart-spec.ts'
import { noMarker, plainLabels, quiet, secondAxes, withFormat, drawnLine, type House } from './defaults.ts'
import { axesAfter, countOf, derivedNumbers, readsPosition, regrouped, settled } from './derived.ts'
import { fromZero, withPlot } from './from-zero.ts'
import { newDots, newGroup, newLine } from './new-series.ts'
import { hasNumbers, paddedData, withoutNumbers, type NewDots, type NewSeries } from './new-data.ts'
import { words } from './looks.ts'
import { straightValue } from './finance-data.ts'

export const seriesKinds = ['column', 'bar', 'line', 'area'] as const
export interface SeriesPlace {
  readonly kind?: GroupKind | undefined
  readonly on?: 'first' | 'second' | undefined
}
type AxesPlot = Extract<Plot, { readonly kind: 'axes' }>
const painted: readonly GroupKind[] = groupKinds
const inOrder = (groups: readonly Group[]): readonly Group[] =>
  groups
    .map((g, i) => ({ g, i }))
    .sort((a, b) => painted.indexOf(a.g.kind) * 1_000 + a.i - painted.indexOf(b.g.kind) * 1_000 - b.i)
    .map((x) => x.g)

export function seated(
  plot: AxesPlot,
  line: Line,
  like: { readonly kind: GroupKind; readonly stack: Stack; readonly on: 'first' | 'second' },
): AxesPlot | Refusal<Wrong> {
  const other = plot.groups.find((g) => g.kind !== like.kind),
    alone = standAlone(like.kind) ?? (other === undefined ? undefined : standAlone(other.kind))
  if (other !== undefined && alone !== undefined)
    return refuse(
      'kinds_cannot_mix',
      `${alone} cannot share a chart with another kind. Change the kind of all series instead`,
    )
  const same = plot.groups.find(
      (g) => g.kind === like.kind && g.on === like.on && (g.stack === like.stack || g.series.length === 0),
    ),
    fresh = newGroup(like.kind, like.stack, like.on, [line])
  const groups =
    same === undefined
      ? some(inOrder([...plot.groups, fresh]))
      : each(plot.groups, (g): Group => (g === same ? { ...g, series: [...g.series, line] } : g))
  if (groups === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  return {
    ...plot,
    groups,
    second: plot.second ?? (like.on === 'second' ? secondAxes(plot.first, line.values.format) : undefined),
  }
}
export const stackFor = (plot: AxesPlot, kind: GroupKind): Stack =>
  kind === 'line' ? 'none' : (plot.groups.find((g) => g.kind === kind)?.stack ?? 'none')

export function withSeries(chart: Chart, added: NewSeries, place: SeriesPlace, source: Source): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    held = movesNumbers(spec, source)
  if (held !== undefined) return held
  if (plot.kind === 'dots') return refuse('needs_data', 'A scatter chart needs x and y for the new series')
  if (spec.finance?.kind === 'bridge' || spec.finance?.kind === 'football_field')
    return refuse('not_that_kind', 'A bridge or a football field has its own series. Change its data instead')
  const count = plot.rows.keys.length,
    given = added.values.values.length
  if (given > count)
    return refuse(
      'different_lengths',
      `The new series has ${given} values and the chart has ${count} rows. Change the data of the whole chart instead`,
    )
  if (!hasNumbers(added.values, added.cells)) return withoutNumbers([added])
  const values = withFormat(paddedData(added.values, count)),
    number = spec.nextSeries,
    base = { ...spec, source, nextSeries: number + 1 }
  if (plot.kind === 'pie' || plot.kind === 'rings') {
    if (place.kind !== undefined || place.on !== undefined)
      return refuse('kinds_cannot_mix', 'A pie cannot share a chart with another kind')
    const like = seriesOf(spec)[0]?.labels,
      line: Line = {
        ...newLine({ name: added.name, values }, number, plot.kind),
        labels: like === undefined ? undefined : { ...like, points: [], cells: undefined },
      }
    return settled({
      ...base,
      plot:
        plot.kind === 'pie'
          ? { ...plot, notShown: [...plot.notShown, line] }
          : { ...plot, series: [...plot.series, line] },
    })
  }
  if (plot.kind === 'blocks')
    return refuse('kinds_cannot_mix', `A ${plot.drawn} shows one series. Change the kind of the chart first`)
  const derived = derivedNumbers(spec),
    usual =
      plot.groups.findLast(
        (g) => g.series.some((s) => !derived.has(s.number)) && (place.on === undefined || g.on === place.on),
      ) ?? plot.groups[0],
    kind = place.kind ?? usual.kind,
    stack = stackFor(plot, kind),
    on = place.on ?? plot.groups.find((g) => g.kind === kind)?.on ?? 'first'
  const like = plot.groups
      .find((g) => g.kind === kind && g.on === on)
      ?.series.find((s) => !derived.has(s.number))?.labels,
    drawn = { kind, stack }
  const line: Line = {
    ...newLine({ name: added.name, values }, number, drawnAs(drawn)),
    labels:
      like === undefined || (like.points.length > 0 && like.shows.length === 0)
        ? undefined
        : {
            ...like,
            points: [],
            cells: undefined,
            place: like.place !== undefined && !ruleOf(drawn).places.includes(like.place) ? undefined : like.place,
          },
  }
  const next = seated(plot, line, { kind, stack, on })
  return isRefusal(next)
    ? next
    : withPlot(settled({ ...base, plot: totalsLast(spec, next) }), (made) => fromZero(made, plot))
}
const totalsLast = (spec: ChartSpec, plot: AxesPlot): AxesPlot => ({
  ...plot,
  groups: each(plot.groups, (g) => {
    const total = spec.finance?.kind === 'stacked_totals' ? spec.finance.total : -1,
      line = g.series.find((s) => s.number === total),
      rest = some(g.series.filter((s) => s !== line))
    return line === undefined || rest === undefined ? g : { ...g, series: [...rest, line] }
  }),
})

export function withDots(chart: Chart, added: NewDots, house: House, source: Source): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    held = movesNumbers(spec, source)
  if (held !== undefined) return held
  if (plot.kind !== 'dots') return refuse('not_that_kind', 'Only a scatter chart takes x and y')
  if (
    added.x.values.length !== added.y.values.length ||
    (added.size !== undefined && added.size.values.length !== added.y.values.length)
  )
    return refuse(
      'different_lengths',
      `There are ${added.x.values.length} values for x and ${added.y.values.length} for y. Each point needs both`,
    )
  if (!hasNumbers(added.y, added.cells)) return withoutNumbers([added])
  if (plot.sized !== (added.size !== undefined))
    return refuse(
      'needs_data',
      plot.sized ? 'A bubble chart needs a size for each point' : 'A scatter chart has no sizes',
    )
  const dots: Dots = newDots(added, spec.nextSeries, plot.sized, house.size - 1)
  return settled({
    ...spec,
    source,
    nextSeries: spec.nextSeries + 1,
    nextRow: Math.max(spec.nextRow, dots.keys.length),
    plot: { ...plot, series: [...plot.series, dots] },
  })
}

export function withStraight(
  chart: Chart,
  at: { readonly value: number } | { readonly averageOf: number },
  axis: Group['on'] | undefined,
  name: string,
  house: House,
  source: Source,
): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    held = movesNumbers(spec, source)
  if (held !== undefined) return held
  if (plot.kind !== 'axes' || plot.groups.some((g) => standAlone(g.kind) !== undefined))
    return refuse('kinds_cannot_mix', 'A straight line needs a chart with columns, lines or areas')
  const of =
      'averageOf' in at ? plot.groups.flatMap((g) => g.series).find((s) => s.number === at.averageOf) : undefined,
    level = 'value' in at ? at.value : straightValue(of?.values.values ?? [])
  if (level === undefined) return refuse('no_numbers', 'There are no numbers to take the average of')
  const on = axis ?? (of === undefined ? undefined : plot.groups.find((g) => g.series.includes(of))?.on) ?? 'first'
  const count = countOf(spec),
    last = plot.rows.keys.at(-1),
    format =
      of?.values.format ??
      plot.groups.find((g) => g.on === on)?.series[0].values.format ??
      plot.groups[0].series[0].values.format
  const flags = [
    'c:showLegendKey',
    'c:showVal',
    'c:showCatName',
    'c:showSerName',
    'c:showPercent',
    'c:showBubbleSize',
  ].map((flag) => ({ name: flag, attributes: { val: flag === 'c:showVal' ? '1' : '0' }, children: [] }))
  const line: Line = {
    number: spec.nextSeries,
    name: { text: name },
    values: { values: Array.from({ length: count }, () => level), format },
    look: drawnLine(quiet, 1.25, 'dashed'),
    marker: noMarker(),
    smooth: false,
    points: [],
    kept: [],
    labels:
      last === undefined
        ? undefined
        : {
            ...plainLabels('above', { shows: [] }),
            points: [
              {
                key: last,
                parts: [
                  words({ size: house.size - 1, colour: quiet }),
                  { name: 'c:dLblPos', attributes: { val: 't' }, children: [] },
                  ...flags,
                ],
              },
            ],
          },
  }
  const next = seated(plot, line, { kind: 'line', stack: 'none', on })
  return isRefusal(next)
    ? next
    : settled({
        ...spec,
        source,
        nextSeries: spec.nextSeries + 1,
        straights: [
          ...spec.straights,
          { series: line.number, ...('averageOf' in at ? { averageOf: at.averageOf } : {}) },
        ],
        plot: next,
      })
}

export function movesNumbers(spec: ChartSpec, source: Source): Refusal<Wrong> | undefined {
  const held = source.kind === 'table' ? readsPosition(spec) : undefined
  return held === undefined
    ? undefined
    : refuse('unknown_content', `This chart has ${held}. They would go on reading the old cells, so remove them first`)
}
export function withoutSeries(chart: Chart, number: number, source: Source): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot, finance } = spec,
    derived = derivedNumbers(spec)
  if ((finance?.kind === 'bridge' || finance?.kind === 'football_field') && derived.has(number))
    return refuse('not_that_kind', 'That is a part of the finance chart. Change its data instead')
  const visible = seriesOf(spec).filter((s) => !derived.has(s.number) || s.number === number)
  if (
    visible.length <= 1 &&
    !spec.straights.some((s) => s.series === number) &&
    !(finance?.kind === 'stacked_totals' && finance.total === number)
  )
    return refuse('last_series', 'It is the last series. Delete the chart instead')
  const held = movesNumbers(spec, source)
  if (held !== undefined) return held
  const next = plotWithout(plot, number)
  return next === undefined
    ? refuse('last_series', 'It is the last series. Delete the chart instead')
    : withPlot(settled({ ...spec, source, plot: next }), (made) => fromZero(made, plot))
}
export function plotWithout(plot: Plot, number: number): Plot | undefined {
  const keeps = <S extends Line | Dots>(s: S): boolean => s.number !== number
  switch (plot.kind) {
    case 'axes': {
      const groups = regrouped(plot.groups.map((group) => ({ group, series: group.series.filter(keeps) })))
      return groups === undefined
        ? undefined
        : {
            ...plot,
            groups,
            ...axesAfter(plot, groups),
            ...(groups.some((g) => g.on === 'second') ? {} : { second: undefined }),
          }
    }
    case 'dots': {
      const series = some(plot.series.filter(keeps))
      return series === undefined ? undefined : { ...plot, series }
    }
    case 'pie': {
      const lines = some([plot.shown, ...plot.notShown].filter(keeps))
      if (lines === undefined) return undefined
      const [shown, ...notShown] = lines
      return { ...plot, shown, notShown }
    }
    case 'rings':
    case 'blocks': {
      const series = some(plot.series.filter(keeps))
      return series === undefined ? undefined : { ...plot, series }
    }
  }
}

const moved = <S extends Line | Dots>(
  list: readonly S[],
  number: number,
  to: number,
  fixed: ReadonlySet<number>,
): readonly S[] => {
  const own = list.find((s) => s.number === number),
    free = list.filter((s) => s !== own && !fixed.has(s.number)),
    rest = list.filter((s) => fixed.has(s.number))
  return own === undefined ? list : [...free.slice(0, to - 1), own, ...free.slice(to - 1), ...rest]
}
export function withSeriesAt(
  chart: Chart,
  move: 'reverse' | { readonly number: number; readonly to: number },
  source: Source,
): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    derived = derivedNumbers(spec),
    held = readsPosition(spec)
  if (held !== undefined)
    return refuse(
      'unknown_content',
      `This chart has ${held}. They are tied to the position of the series, so remove them first`,
    )
  if (move === 'reverse') {
    if (
      plot.kind !== 'axes' ||
      plot.groups.length !== 1 ||
      plot.groups[0].kind !== 'area' ||
      plot.groups[0].stack === 'none' ||
      plot.groups[0].series.length < 2 ||
      derived.size > 0
    )
      return refuse('not_that_kind', 'Choose a stacked area chart with at least two layers')
    const group = plot.groups[0],
      series = some(group.series.toReversed())
    return series === undefined
      ? refuse('no_numbers', 'A chart needs at least one series')
      : settled({ ...spec, source, plot: { ...plot, groups: [{ ...group, series }] } })
  }
  const { number, to } = move
  if (derived.has(number))
    return refuse('not_that_kind', 'That series belongs to the finance chart, and keeps its place')
  const stock = plot.kind === 'axes' ? stockNamed(plot.groups[0].kind) : undefined
  if (stock !== undefined) return refuse('not_that_kind', stockSeries[stock])
  const placed = (): Plot | undefined => {
    switch (plot.kind) {
      case 'axes': {
        const groups = regrouped(
          plot.groups.map((group) => ({ group, series: moved(group.series, number, to, derived) })),
        )
        return groups === undefined ? undefined : { ...plot, groups }
      }
      case 'dots': {
        const series = some(moved(plot.series, number, to, derived))
        return series === undefined ? undefined : { ...plot, series }
      }
      case 'pie': {
        const lines = some(moved([plot.shown, ...plot.notShown], number, to, derived))
        if (lines === undefined) return undefined
        const [shown, ...notShown] = lines
        return { ...plot, shown, notShown }
      }
      case 'rings':
      case 'blocks': {
        const series = some(moved(plot.series, number, to, derived))
        return series === undefined ? undefined : { ...plot, series }
      }
    }
  }
  const next = placed()
  return next === undefined
    ? refuse('no_numbers', 'A chart needs at least one series')
    : settled({ ...spec, source, plot: next })
}
