import { isRefusal, refuse, some, type Refusal } from '@office/core'
import { drawnAs, isRound, linesOf, type Chart, type Wrong } from './chart.ts'
import { isStock, type Group, type GroupKind, type Plot } from './chart-spec.ts'
import { lostPieces, styledFor } from './convert-series.ts'
import { derivedNumbers, settled } from './derived.ts'
import { seated, stackFor } from './change-series.ts'
import { fromZero, withPlot } from './from-zero.ts'
import { newGroup } from './new-series.ts'
import { wouldLose } from './kind-options.ts'
import { flat, upright } from './change-kind.ts'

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
  if (isStock(kind) || isStock(home.kind))
    return refuse(
      'kinds_cannot_mix',
      'All series of a stock chart share one kind and one axis. Change the kind of all series',
    )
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
