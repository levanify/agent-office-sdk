import { isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { z } from 'zod'
import { saveChart, storedChart } from '../charts/chart-files.ts'
import { keyNamed } from '../charts/find-in-chart.ts'
import type { ChartSeat, HasCharts } from '../charts/has-charts.ts'
import { withReadableLabels } from '../charts/label-colours.ts'
import { chartKinds, newChart } from '../charts/new-chart.ts'
import { Link, LinkId } from '../model/margin.ts'
import { ChartSource, gather } from './chart-source.ts'
import { linksOf, newLinks, type ChartHere, type ChartReason } from './chart-step.ts'
import { PointRef } from './chart-words.ts'

export const ChartName = z.string().min(1).max(200)
export const ChartMade = z.strictObject({
  kind: z.enum(chartKinds), data: ChartSource, title: z.string().max(2_000).optional().describe('Say what the chart shows, such as "Revenue doubled in four years"'), name: ChartName.optional(),
  totals: z.array(PointRef).max(1_000).optional().describe('For a bridge, the bars that are totals. Without it, the first and the last'),
})
type Seated = ChartSeat | Refusal<'invalid'>
type Made = ChartHere | Refusal<ChartReason>
export function addedChart(file: HasCharts, seat: Seated, input: z.infer<typeof ChartMade>, context: Context): Made {
  if (isRefusal(seat)) return seat
  const gathered = gather(file.charts, context, input.data, seat.at)
  if (isRefusal(gathered)) return gathered
  const { data } = gathered, totals: number[] = []
  if (data.kind === 'table') for (const wanted of input.totals ?? []) {
    const count = data.series[0]?.values.values.length ?? 0, at = keyNamed(Array.from({ length: count }, (_, i) => i), data.labels, wanted)
    if (isRefusal(at)) return at
    totals.push(at)
  }
  const source = file.kind === 'sheet' ? { kind: 'placed' } as const : { kind: 'table', sheet: 'Sheet1', row: 1, column: 1 } as const
  const house = file.charts.house(seat.at), chart = newChart({ kind: input.kind, data, title: input.title, source, totals: input.totals === undefined ? undefined : [...new Set(totals)].sort((a, b) => a - b) }, house)
  return isRefusal(chart) ? chart : { seat, chart: storedChart(file.charts.fresh(saveChart(withReadableLabels(chart, undefined, house)))), links: newLinks(gathered.links) }
}
export function copiedChart(file: HasCharts, address: string, seatLike: (old: ChartSeat) => Seated, context: Context): Made {
  const at = file.charts.find(address)
  if (isRefusal(at)) return at
  const files = file.charts.files(at), old = file.charts.seatOf(at)
  if (files === undefined || old === undefined) return refuse('deleted', 'That chart is no longer there')
  const chosen = seatLike(old)
  if (isRefusal(chosen)) return chosen
  const seat = file.charts.copied?.(chosen, at) ?? chosen
  const links = linksOf(file, at).map((l) => Link.parse({ ...l, id: LinkId.parse(`l_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`), at: seat.at }))
  return { seat, chart: storedChart(files), links: newLinks(links) }
}
