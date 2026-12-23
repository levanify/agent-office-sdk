import { each, isRefusal, refuse, type Refusal } from '@office/core'
import { bridgeConnectors, type OwnFinance } from './finance-data.ts'
import { gaugeAgain } from './gauge.ts'
import { withLine, type LineChange } from './looks.ts'
import { growthFrom } from './growth-arrow.ts'
import { linesOf, type Chart, type Wrong } from './chart.ts'
import type { ChartSpec, Data, Finance, Rows, Source } from './chart-spec.ts'
import type { House } from './defaults.ts'
import { settled } from './derived.ts'
import { fromZero, withPlot } from './from-zero.ts'
import { bridge, countFrom, footballField } from './finance-chart.ts'
import type { NewTable } from './new-data.ts'

type Own = Extract<Finance, { readonly kind: 'bridge' | 'football_field' }>
const totalsAfter = (totals: readonly number[], before: Rows, keys: readonly number[]): readonly number[] => {
  const there = new Set(keys),
    kept = totals.filter((key) => there.has(key)),
    first = before.keys[0],
    last = before.keys.at(-1),
    next = new Set(kept)
  if (first !== undefined && totals.includes(first) && keys[0] !== undefined) next.add(keys[0])
  if (last !== undefined && totals.includes(last) && keys.length > 1) next.add(keys.at(-1) ?? 0)
  return keys.filter((key) => next.has(key) && (key === keys[0] || key === keys.at(-1) || kept.includes(key)))
}
export function financeAgain(
  spec: ChartSpec,
  finance: OwnFinance,
  data: NewTable & { readonly keys: readonly number[]; readonly nextRow: number },
  house: House,
  source: Source,
): Chart | Refusal<Wrong> {
  const { plot } = spec,
    [first, second, third] = data.series
  const rows: Rows = { keys: data.keys, labels: data.labels }
  if (finance.kind === 'gauge' && first !== undefined)
    return data.series.length > 1
      ? refuse(
          'not_that_kind',
          'A gauge takes one series: the value, the minimum, where each further band starts, then the maximum',
        )
      : gaugeAgain({ ...spec, source, nextRow: data.nextRow }, { ...finance, dial: first.values }, rows, house)
  if (plot.kind !== 'axes' || finance.kind === 'gauge' || first === undefined)
    return refuse('no_numbers', 'There are no numbers to draw')
  const moved = { ...spec, source, nextRow: data.nextRow, plot: { ...plot, rows } }
  if (finance.kind === 'bridge')
    return data.series.length > 1
      ? refuse('not_that_kind', 'A bridge takes one series: the first total, then each change, then the last total')
      : rebuilt(
          moved,
          { ...finance, steps: first.values, totals: totalsAfter(finance.totals, plot.rows, data.keys) },
          house,
        )
  if (second === undefined || data.series.length > 3)
    return refuse(
      'not_that_kind',
      'A football field takes two or three series: low, then middle if there is one, then high',
    )
  return rebuilt(
    moved,
    {
      ...finance,
      low: first.values,
      high: (third ?? second).values,
      middle: third === undefined ? undefined : second.values,
    },
    house,
  )
}
export function rebuilt(spec: ChartSpec, finance: Own, house: House): Chart | Refusal<Wrong> {
  const { plot } = spec,
    counter = countFrom(spec.nextSeries)
  if (plot.kind !== 'axes') return refuse('not_that_kind', 'This chart has no such parts')
  const before = { lines: linesOf(spec), groups: plot.groups },
    size = house.size - 1
  const made =
    finance.kind === 'bridge'
      ? bridge(finance.steps, finance.totals, plot.rows.keys, size, counter, before, finance)
      : footballField(finance.low, finance.high, finance.middle, size, counter, before, finance)
  if (isRefusal(made)) return made
  return settled({
    ...spec,
    nextSeries: counter.next(),
    finance: made.finance,
    plot: { ...plot, groups: made.groups },
    legend:
      spec.legend === undefined
        ? undefined
        : { ...spec.legend, leftOut: [...new Set([...spec.legend.leftOut, ...made.hidden])].sort((a, b) => a - b) },
  })
}

export interface FinanceChange {
  readonly connectors?: LineChange | undefined
  readonly totals?: readonly number[] | undefined
  readonly low?: Data | undefined
  readonly high?: Data | undefined
  readonly middle?: Data | null | undefined
  readonly growth?:
    | {
        readonly series?: number | undefined
        readonly from?: number | undefined
        readonly to?: number | undefined
        readonly periods?: number | null | undefined
      }
    | undefined
}
export function withFinanceParts(chart: Chart, change: FinanceChange, house: House): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { finance } = spec,
    markers = change.low !== undefined || change.high !== undefined || change.middle !== undefined
  const { connectors } = change
  if (connectors !== undefined && finance?.kind !== 'bridge')
    return refuse('not_that_kind', 'Only a bridge has connectors between steps')
  if (
    connectors !== undefined &&
    connectors.colour === undefined &&
    connectors.width === undefined &&
    connectors.dash === undefined
  )
    return refuse('invalid', 'Choose a connector colour, width or dash pattern')
  if (change.totals !== undefined && finance?.kind !== 'bridge')
    return refuse('not_that_kind', 'Only a bridge has bars that are totals')
  if (markers && finance?.kind !== 'football_field')
    return refuse('not_that_kind', 'Only a football field has low, middle and high markers')
  if (change.growth !== undefined && finance?.kind !== 'growth')
    return refuse('not_that_kind', 'Only a line with a growth arrow has a start and an end')
  const count = chart.spec.plot.kind === 'axes' ? chart.spec.plot.rows.keys.length : 0,
    odd = [change.low, change.middle ?? undefined, change.high].find(
      (d) => d !== undefined && d.values.length !== count,
    )
  if (odd !== undefined)
    return refuse(
      'different_lengths',
      `The football field has ${count} rows, and here are ${odd.values.length} values. Give one for each row`,
    )
  switch (finance?.kind) {
    case 'bridge': {
      const changed =
        change.totals === undefined
          ? chart
          : withPlot(rebuilt(spec, { ...finance, totals: change.totals }, house), (made) => fromZero(made, spec.plot))
      if (isRefusal(changed) || connectors === undefined) return changed
      const { plot } = changed.spec,
        joins = bridgeConnectors(finance)
      if (plot.kind !== 'axes') return refuse('not_that_kind', 'A bridge needs axes')
      const groups = each(plot.groups, (group) => ({
        ...group,
        series: each(group.series, (line) =>
          joins.includes(line.number) ? { ...line, look: withLine(line.look, connectors) } : line,
        ),
      }))
      return settled({ ...changed.spec, plot: { ...plot, groups } })
    }
    case 'football_field':
      return markers
        ? rebuilt(
            spec,
            {
              ...finance,
              low: change.low ?? finance.low,
              high: change.high ?? finance.high,
              middle: change.middle === null ? undefined : (change.middle ?? finance.middle),
            },
            house,
          )
        : chart
    case 'growth': {
      const { growth } = change
      if (growth === undefined) return chart
      const next: Finance = {
        ...finance,
        series: growth.series ?? finance.series,
        fromRow: growth.from ?? finance.fromRow,
        toRow: growth.to ?? finance.toRow,
        periods: growth.periods === null ? undefined : (growth.periods ?? finance.periods),
      }
      return growthFrom(spec, next) === undefined
        ? refuse('invalid', 'The arrow needs two different points, both with a number above zero')
        : settled({ ...spec, finance: next })
    }
    case 'gauge':
    case 'stacked_totals':
    case undefined:
      return refuse('not_that_kind', 'This chart has no parts of its own to set')
  }
}
