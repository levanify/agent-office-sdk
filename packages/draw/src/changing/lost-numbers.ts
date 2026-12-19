import { type Refusal, isRefusal, UserText } from '@office/core'
import { withData } from '../charts/change-data.ts'
import { makeChart } from '../charts/chart.ts'
import type { Data } from '../charts/chart-spec.ts'
import type { HasCharts } from '../charts/has-charts.ts'
import type { Link } from '../model/margin.ts'
import { chartAt, chartStep, dataOf, linksOf, type ChartReason, type ChartStep } from './chart-step.ts'
import { heldData } from './linked-charts.ts'

export const lostNumber = UserText.parse('[number missing]')
const ofNumbers: ReadonlySet<string | undefined> = new Set(['columns', 'table', 'values', 'x', 'y', 'size', undefined])
const emptied = (data: Data): Data => ({ ...data, values: data.values.map(() => null) })
export function withoutLost(file: HasCharts, at: string, isLost: (link: Link) => boolean): ChartStep | Refusal<ChartReason> | undefined {
  const lost = linksOf(file, at).filter((l) => isLost(l) && ofNumbers.has(l.feeds?.part)), found = chartAt(file, at)
  if (lost.length === 0 || isRefusal(found)) return undefined
  const chart = dataOf(found), { data, numbers } = heldData(chart.spec), waits = { address: at, waits: true }
  const isFed = (i: number): boolean => lost.some((l) => l.feeds === undefined || l.feeds.series.some((n) => n === numbers[i]))
  const next = data.kind === 'dots'
    ? { ...data, series: data.series.map((s, i) => (isFed(i) ? { ...s, cells: waits, x: emptied(s.x), y: emptied(s.y), ...(s.size === undefined ? {} : { size: emptied(s.size) }) } : s)) }
    : { ...data, series: data.series.map((s, i) => (isFed(i) ? { ...s, cells: waits, values: emptied(s.values) } : s)) }
  const open = makeChart({ ...chart.spec, blanks: 'gap' }), made = isRefusal(open) ? open : withData(open, next, found.house, found.source)
  return isRefusal(made) ? made : chartStep(found, made, [], 'all_numbers')
}
