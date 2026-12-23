import { each, isRefusal, refuse, some, type Refusal } from '@office/core'
import { element } from '@office/ooxml'
import { drawnAs, isRound, linesOf, standAlone, type Chart, type Wrong } from './chart.ts'
import type { Drawn } from './chart-rules.data.ts'
import type {
  Axes,
  Axis,
  ChartSpec,
  Data,
  Group,
  GroupKind,
  Line,
  Plot,
  RowLabels,
  Rows,
  Source,
} from './chart-spec.ts'
import { lostPieces, styledFor } from './convert-series.ts'
import { legendAt, plainLabels, radarAxes, usualAxes, type House } from './defaults.ts'
import { derivedNumbers, movedData, readsPosition, settled } from './derived.ts'
import { seated, stackFor } from './change-series.ts'
import { fromZero, withPlot } from './from-zero.ts'
import { newGroup, newLine } from './new-chart.ts'
import { words } from './looks.ts'
import { largest } from './largest.ts'
import { onAxes, sharedX, wouldLose, type KindChange } from './kind-options.ts'
import { asDots } from './to-points.ts'
export { plainChartKinds } from './kind-options.ts'
function upright(axes: Axes): Axes {
  return {
    x: { ...axes.x, side: 'bottom', backwards: false },
    y: {
      ...axes.y,
      side: 'left',
      crosses: axes.y.crosses === 'most' ? 'auto' : axes.y.crosses,
      title: turnedTitle(axes.y, true),
    },
  }
}
const flat = (axes: Axes): Axes => ({
  x: { ...axes.x, side: 'left', backwards: true },
  y: { ...axes.y, side: 'bottom', crosses: 'most', title: turnedTitle(axes.y, false) },
})
const turnedTitle = (axis: Axis, up: boolean): Axis['title'] => {
  const { title } = axis,
    rich = title?.rich
  if (title === undefined || rich === undefined) return title
  return {
    ...title,
    rich: {
      ...rich,
      children: rich.children.map((c) =>
        typeof c === 'string' || c.name !== 'a:bodyPr'
          ? c
          : element(
              'a:bodyPr',
              { ...c.attributes, rot: up ? -5_400_000 : 0, vert: 'horz' },
              c.children.filter((x) => typeof x !== 'string'),
            ),
      ),
    },
  }
}
const asPercent = (axes: Axes, percent: boolean, was: boolean, format: string | undefined): Axes =>
  percent === was
    ? axes
    : {
        x: axes.x,
        y: {
          ...axes.y,
          least: undefined,
          most: undefined,
          every: undefined,
          minorEvery: undefined,
          unit: undefined,
          format: percent ? { code: '0%', linked: false } : { code: format ?? 'General', linked: true },
        },
      }

export function withKind(chart: Chart, change: KindChange, house: House, source: Source): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    to = onAxes[change.kind]
  if (change.kind === 'scatter' || change.kind === 'bubble') return asDots(spec, change, source)
  if ((plot.kind === 'pie' && change.kind === 'pie') || (plot.kind === 'rings' && change.kind === 'doughnut'))
    return chart
  if (spec.finance?.kind === 'growth' && change.kind === 'line') return chart
  if (plot.kind === 'dots') return fromDots(spec, plot, change, house, source)
  const drawn: Drawn =
      to === undefined ? (change.kind === 'pie' ? 'pie' : 'rings') : drawnAs({ kind: to[0], stack: to[1] }),
    derived = new Set([...derivedNumbers(spec)].filter((n) => !spec.straights.some((s) => s.series === n)))
  const lines = some(plainLines(spec, derived)),
    lost = wouldLose(
      (lines ?? []).flatMap((l) => lostPieces(l, drawn)),
      change.mayLose,
    )
  if (lines === undefined) return refuse('no_numbers', 'A chart needs at least one series')
  if (lost !== undefined) return lost
  const homes = new Map(
    plot.kind === 'axes'
      ? plot.groups.flatMap((g) => g.series.map((s): readonly [number, Drawn] => [s.number, drawnAs(g)]))
      : [],
  )
  const was = (l: Line): Drawn =>
      plot.kind === 'axes' ? (homes.get(l.number) ?? 'column') : plot.kind === 'pie' ? 'pie' : 'rings',
    next = each(lines, (l) => styledFor(l, was(l), drawn)),
    common = {
      ...spec,
      finance: undefined,
      source: spec.finance === undefined || spec.finance.kind === 'growth' ? spec.source : source,
    }
  if (to === undefined) {
    const shownLabels =
      next[0].labels?.shows.length === undefined || next[0].labels.shows.length === 0
        ? plainLabels(drawn === 'pie' ? 'outside_end' : undefined, {
            shows: drawn === 'pie' ? ['category', 'percent'] : ['percent'],
            separator: drawn === 'pie' ? '\n' : undefined,
            format: { code: '0%', linked: false },
            words: words({
              size: house.size - 1,
              ...(drawn === 'pie' ? {} : { bold: true, colour: { theme: 'light1' } }),
            }),
          })
        : undefined
    const slices = each(next, (l) => ({
        ...l,
        labels: shownLabels ?? l.labels,
        kept: l.kept.filter((k) => k.name !== 'c:trendline' && k.name !== 'c:errBars'),
      })),
      [shown, ...notShown] = slices
    const round = {
      rows: plot.rows,
      turned: plot.kind === 'axes' ? 0 : plot.turned,
      pin: plot.kind === 'axes' ? undefined : plot.pin,
      varied: true,
      kept: [],
    }
    if (drawn === 'pie' && shown.values.values.some((v) => typeof v === 'number' && v < 0))
      return refuse('not_that_kind', 'A pie cannot show a value below zero')
    const legend =
      drawn === 'rings'
        ? (spec.legend ?? legendAt('bottom'))
        : spec.legend === undefined
          ? undefined
          : { ...spec.legend, leftOut: [] }
    return settled({
      ...common,
      straights: [],
      legend,
      plot:
        drawn === 'pie'
          ? { ...round, kind: 'pie', shown, notShown }
          : { ...round, kind: 'rings', series: slices, hole: 60 },
    })
  }
  const [kind, stack] = to,
    percentBefore = plot.kind === 'axes' && plot.groups.every((g) => g.stack === 'percent'),
    straight = new Set(spec.straights.map((s) => s.series)),
    own = some(next.filter((l) => !straight.has(l.number))) ?? next
  const alone = standAlone(kind)
  if (alone !== undefined && straight.size > 0)
    return refuse('kinds_cannot_mix', `${alone} cannot share a chart with a straight line. Remove it first`)
  const axes =
      plot.kind === 'axes'
        ? plot.first
        : isRound({ kind })
          ? radarAxes(plot.rows.labels, own[0].values.format)
          : usualAxes(plot.rows.labels, own[0].values.format, false, true),
    wasFlat = axes.x.side === 'left' || axes.x.side === 'right'
  const round = isRound({ kind }),
    rounds = plot.kind === 'axes' && round !== isRound(plot.groups[0]),
    fresh = round ? radarAxes : (labels: RowLabels, format?: string) => usualAxes(labels, format, kind === 'bar', true)
  const turned = rounds
    ? sameScale(fresh(plot.rows.labels, own[0].values.format), axes)
    : (kind === 'bar') === wasFlat
      ? axes
      : kind === 'bar'
        ? flat(axes)
        : upright(axes)
  const previous = plot.kind === 'axes' && plot.groups.length === 1 ? plot.groups[0] : undefined
  const rotating =
    spec.finance === undefined &&
    (previous?.kind === 'bar' || previous?.kind === 'column') &&
    (kind === 'bar' || kind === 'column')
  const group =
    previous !== undefined && (previous.kind === kind || rotating)
      ? {
          ...previous,
          kind,
          stack,
          overlap: previous.stack === stack ? previous.overlap : newGroup(kind, stack, 'first', own).overlap,
          series: own,
        }
      : newGroup(kind, stack, 'first', own)
  const lineBack =
      plot.kind === 'axes' ? plot.groups.flatMap((g) => g.series).filter((s) => straight.has(s.number)) : [],
    lineGroup = some(lineBack),
    legend =
      plot.kind === 'axes'
        ? spec.finance === undefined || spec.finance.kind === 'growth'
          ? spec.legend
          : own.length > 1
            ? (spec.legend ?? legendAt('bottom'))
            : undefined
        : own.length > 1
          ? (spec.legend ?? legendAt('bottom'))
          : undefined
  return withPlot(
    settled({
      ...common,
      legend,
      table: round ? undefined : common.table,
      plot: {
        kind: 'axes',
        rows: plot.rows,
        groups: lineGroup === undefined ? [group] : [group, newGroup('line', 'none', 'first', lineGroup)],
        first: asPercent(turned, stack === 'percent', percentBefore, own[0].values.format),
      },
    }),
    (made) => fromZero(made, plot),
  )
}
function sameScale(fresh: Axes, { y }: Axes): Axes {
  const { least, most, every, log, format, unit, backwards, words } = y
  return { x: fresh.x, y: { ...fresh.y, least, most, every, log, format, unit, backwards, words } }
}
function plainLines(spec: ChartSpec, derived: ReadonlySet<number>): readonly Line[] {
  const { finance } = spec,
    like = (data: Data, number: number, name: string): Line => ({
      ...newLine({ name: { text: name }, values: data }, number, 'column'),
    })
  if (finance?.kind === 'bridge') return [like(finance.steps, finance.parts.total, 'Change')]
  if (finance?.kind === 'football_field')
    return [
      like(finance.low, finance.parts.base, 'Low'),
      ...(finance.middle === undefined ? [] : [like(finance.middle, finance.parts.lower, 'Middle')]),
      like(finance.high, finance.middle === undefined ? finance.parts.lower : finance.parts.upper, 'High'),
    ]
  return linesOf(spec).filter((l) => !derived.has(l.number))
}

function fromDots(
  spec: ChartSpec,
  plot: Extract<Plot, { readonly kind: 'dots' }>,
  change: KindChange,
  house: House,
  source: Source,
): Chart | Refusal<Wrong> {
  const [first] = plot.series,
    shared = sharedX(plot),
    to = onAxes[change.kind],
    drawn: Drawn = to === undefined ? (change.kind === 'pie' ? 'pie' : 'rings') : drawnAs({ kind: to[0], stack: to[1] })
  const given = change.labels,
    count = largest(plot.series.map((s) => s.y.values.length)),
    lost = wouldLose(
      plot.series.flatMap((s) => lostPieces(s, drawn)),
      change.mayLose,
    )
  if (readsPosition(spec) !== undefined)
    return refuse('unknown_content', `This chart has ${readsPosition(spec) ?? ''}. Remove them first`)
  if (lost !== undefined) return lost
  if (given === undefined && !shared)
    return refuse('needs_data', 'The series have different x values, so this kind needs labels. Give them as "labels"')
  if (given !== undefined && largest(given.levels.map((l) => l.length)) !== count)
    return refuse('different_lengths', `There are ${count} points, so ${count} labels are needed`)
  const wordy = first.x.values.some((v) => typeof v === 'string'),
    rows: Rows = {
      keys: Array.from({ length: count }, (_, i) => first.keys[i] ?? i),
      labels:
        given ??
        (wordy
          ? { kind: 'text', levels: [first.x.values], from: first.x.from }
          : {
              kind: 'numbers',
              levels: [first.x.values],
              from: first.x.from,
              format: first.x.format,
              formats: first.x.formats,
            }),
    }
  const lines = each(plot.series, (s): Line => {
    const place = new Map(s.keys.map((key, i) => [key, i])),
      onRow = <T extends { readonly key: number }>(list: readonly T[]): readonly T[] =>
        list.flatMap((p) => {
          const key = rows.keys[place.get(p.key) ?? -1]
          return key === undefined ? [] : [{ ...p, key }]
        })
    const { number, name, look, marker, smooth, points, labels, kept } = s,
      styled = styledFor(
        {
          number,
          name,
          look,
          marker,
          smooth,
          points: onRow(points),
          labels: labels === undefined ? undefined : { ...labels, points: onRow(labels.points) },
          kept,
        },
        plot.sized ? 'bubble' : 'dots',
        'column',
      )
    return { ...styled, values: movedLength(s.y, count) }
  })
  const legend = lines.length > 1 ? (spec.legend ?? legendAt('bottom')) : undefined,
    columns: ChartSpec = {
      ...spec,
      source: given === undefined ? spec.source : source,
      legend,
      nextRow: largest(
        rows.keys.map((k) => k + 1),
        spec.nextRow,
      ),
      plot: {
        kind: 'axes',
        rows,
        groups: [newGroup('column', 'none', 'first', lines)],
        first: usualAxes(rows.labels, first.y.format, false, true),
      },
    }
  const chart = to?.[0] === 'line' ? settled(columns) : withPlot(settled(columns), (made) => fromZero(made))
  return isRefusal(chart) ? chart : withKind(chart, change, house, source)
}
const movedLength = (data: Data, count: number): Data =>
  data.values.length === count
    ? data
    : {
        ...movedData(
          data,
          data.values.map((_, i) => i),
          Array.from({ length: count }, (_, i) => i),
        ),
        from: data.from,
      }

export function withSeriesKind(
  chart: Chart,
  number: number,
  to: { readonly kind?: GroupKind | undefined; readonly on?: 'first' | 'second' | undefined },
  mayLose: boolean | undefined,
): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec,
    derived = derivedNumbers(spec)
  if (plot.kind !== 'axes')
    return refuse('kinds_cannot_mix', 'In this chart all series have one kind. Change the kind of the whole chart')
  const home = plot.groups.find((g) => g.series.some((s) => s.number === number)),
    line = home?.series.find((s) => s.number === number)
  if (home === undefined || line === undefined) return refuse('invalid', 'That series is not in the chart')
  if (derived.has(number) && !spec.straights.some((s) => s.series === number))
    return refuse('not_that_kind', 'That series is a part of the finance chart, and keeps its kind')
  const kind = to.kind ?? home.kind,
    on = to.on ?? home.on,
    stack = kind === home.kind ? home.stack : stackFor(plot, kind)
  if (kind === home.kind && on === home.on) return chart
  if (isRound({ kind }) || isRound(home))
    return refuse(
      'kinds_cannot_mix',
      'All series of a radar chart share one kind and one axis. Change the kind of all series',
    )
  const lost = wouldLose(lostPieces(line, drawnAs({ kind, stack })), mayLose)
  if (lost !== undefined) return lost
  const moving = new Set([number])
  if (on !== home.on) {
    const lines = new Set(
      plot.groups.filter((g) => g.kind === 'line' && g.on === home.on).flatMap((g) => g.series.map((s) => s.number)),
    )
    for (const source of moving) {
      for (const s of spec.straights) if (s.averageOf === source && lines.has(s.series)) moving.add(s.series)
    }
  }
  const rest = plot.groups.flatMap((g): readonly Group[] => {
    const series = some(g.series.filter((s) => !moving.has(s.number)))
    return series === undefined ? [] : [{ ...g, series }]
  })
  if (on === 'second' && !rest.some((g) => g.on === 'first'))
    return refuse('no_first_axis', 'Something has to stay on the first axis')
  const styled = styledFor(line, drawnAs(home), drawnAs({ kind, stack })),
    others = some(rest)
  let next: Extract<Plot, { readonly kind: 'axes' }> | Refusal<Wrong> =
    others === undefined
      ? {
          ...plot,
          groups: [newGroup(kind, stack, 'first', [styled])],
          second: undefined,
          first:
            (kind === 'bar') === (plot.first.x.side === 'left')
              ? plot.first
              : kind === 'bar'
                ? flat(plot.first)
                : upright(plot.first),
        }
      : seated({ ...plot, groups: others }, styled, { kind, stack, on })
  if (isRefusal(next)) return next
  if (moving.size > 1) {
    for (const s of linesOf(spec)) {
      if (s.number === number || !moving.has(s.number)) continue
      next = seated(next, s, { kind: 'line', stack: 'none', on })
      if (isRefusal(next)) return next
    }
  }
  return withPlot(settled({ ...spec, plot: next }), (made) => fromZero(made, plot))
}
