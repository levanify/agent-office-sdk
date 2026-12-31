import { boxLines, boxPoints, type BoxOptions } from '../charts/box-plot.ts'
import { withStyle } from '../charts/change-look.ts'
import { paretoAxes, rankedCategories } from '../charts/pareto.ts'
import { frequencyTable, maximumBins } from '../charts/distribution.ts'
import { taking, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { saveChart, storedChart } from '../charts/chart-files.ts'
import { keyNamed } from '../charts/find-in-chart.ts'
import type { ChartSeat, HasCharts } from '../charts/has-charts.ts'
import { withReadableLabels } from '../charts/label-colours.ts'
import { chartKinds } from '../charts/chart-kinds.data.ts'
import { stockNamed } from '../charts/chart-spec.ts'
import { newChart } from '../charts/new-chart.ts'
import { Link, LinkId } from '../model/margin.ts'
import { WholeChartSource, gather } from './chart-source.ts'
import { linksOf, newLinks, type ChartHere, type ChartReason } from './chart-step.ts'
import { PointRef } from './chart-words.ts'
const readLink = Schema.decodeUnknownSync(Link),
  readLinkId = Schema.decodeUnknownSync(LinkId)

export const ChartName = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))
export const ChartMade = taking({
  pareto: Schema.optional(
    taking({ threshold: Schema.optional(Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1))) }),
  ),
  snapshotBins: Schema.optional(
    Schema.Union([
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(maximumBins)),
      Schema.Array(Schema.Finite).check(Schema.isMinLength(1), Schema.isMaxLength(maximumBins - 1)),
    ]),
  ).annotate({ description: 'Count or upper bounds. Column or Pareto combo.' }),
  kind: Schema.Literals(chartKinds).annotate({
    description:
      'Funnel, treemap, sunburst, gauge: one series. Gauge: value, minimum, band starts, maximum. Candlestick: open, high, low, close. High_low_close: no open. Football_field: low, high, optional middle between',
  }),
  data: WholeChartSource,
  title: Schema.optional(Schema.String.check(Schema.isMaxLength(2_000))),
  name: Schema.optional(ChartName),
  totals: Schema.optional(Schema.Array(PointRef).check(Schema.isMaxLength(1_000))).annotate({
    description: 'Bridge totals, default first and last',
  }),
})
type Seated = ChartSeat | Refusal<'invalid'>
type Made = ChartHere | Refusal<ChartReason>
export function addedChart(
  file: HasCharts,
  seat: Seated,
  input: typeof ChartMade.Type & { readonly snapshotBox?: BoxOptions | undefined },
  context: Context,
): Made {
  if (isRefusal(seat)) return seat
  if (
    input.snapshotBox !== undefined &&
    (file.kind !== 'sheet' ||
      input.kind !== 'scatter' ||
      input.snapshotBins !== undefined ||
      input.pareto !== undefined ||
      input.totals !== undefined ||
      input.data.artifact !== undefined ||
      input.data.series?.length !== 1)
  )
    return refuse(
      'invalid',
      'For a box and whisker snapshot choose scatter and one local sample, without bins, Pareto settings or totals',
    )
  if (input.pareto !== undefined && input.data.ids !== undefined)
    return refuse('invalid', 'Pareto uses distinct category names instead of IDs')
  if (
    input.pareto !== undefined &&
    (input.snapshotBins !== undefined || input.kind !== 'combo' || input.totals !== undefined)
  )
    return refuse('invalid', 'Use a combo with one category series for Pareto')
  if (input.snapshotBins !== undefined && (input.data.artifact !== undefined || input.totals !== undefined))
    return refuse('invalid', 'Use a local sample without linked files or bridge totals')
  const gathered = gather(file.charts, context, input.data, seat.at, stockNamed(input.kind))
  if (isRefusal(gathered)) return gathered
  const data =
    input.snapshotBox !== undefined
      ? boxPoints(gathered.data, input.snapshotBox)
      : input.pareto !== undefined
        ? rankedCategories(gathered.data, input.pareto)
        : input.snapshotBins === undefined
          ? gathered.data
          : frequencyTable(gathered.data, input.kind, input.snapshotBins)
  if (isRefusal(data)) return data
  const totals: number[] = []
  if (data.kind === 'table')
    for (const wanted of input.totals ?? []) {
      const count = data.series[0]?.values.values.length ?? 0,
        at = keyNamed(
          Array.from({ length: count }, (_, i) => i),
          data.labels,
          wanted,
        )
      if (isRefusal(at)) return at
      totals.push(at)
    }
  const source =
    file.kind === 'sheet'
      ? ({ kind: 'placed' } as const)
      : ({ kind: 'table', sheet: 'Sheet1', row: 1, column: 1 } as const)
  const house = file.charts.house(seat.at),
    base = newChart(
      {
        kind: input.kind,
        data,
        title: input.title,
        source,
        totals: input.totals === undefined ? undefined : [...new Set(totals)].sort((a, b) => a - b),
      },
      house,
    )
  if (isRefusal(base)) return base
  const chart =
    input.snapshotBox !== undefined
      ? boxLines(base)
      : input.pareto !== undefined
        ? paretoAxes(base, input.pareto)
        : input.snapshotBins !== undefined && input.kind === 'column'
          ? withStyle(base, { gap: 0 }, house, [])
          : base
  return isRefusal(chart)
    ? chart
    : {
        seat,
        chart: storedChart(file.charts.fresh(saveChart(withReadableLabels(chart, undefined, house)))),
        links: newLinks(gathered.links),
      }
}
export function copiedChart(
  file: HasCharts,
  address: string,
  seatLike: (old: ChartSeat) => Seated,
  context: Context,
): Made {
  const at = file.charts.find(address)
  if (isRefusal(at)) return at
  const files = file.charts.files(at),
    old = file.charts.seatOf(at)
  if (files === undefined || old === undefined) return refuse('deleted', 'That chart is no longer there')
  const chosen = seatLike(old)
  if (isRefusal(chosen)) return chosen
  const seat = file.charts.copied?.(chosen, at) ?? chosen
  const links = linksOf(file, at).map((l) =>
    readLink({
      ...l,
      id: readLinkId(`l_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`),
      at: seat.at,
    }),
  )
  return { seat, chart: storedChart(files), links: newLinks(links) }
}
