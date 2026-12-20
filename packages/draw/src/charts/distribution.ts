import { isRefusal, refuse, type Refusal } from '@office/core'
import type { NewData, NewTable } from './new-data.ts'

export const maximumBins = 512
export interface SampleOptions { readonly bins?: number | readonly number[]; readonly median?: 'include' | 'exclude' }
interface Bin { readonly lower: number | undefined; readonly upper: number | undefined; readonly count: number }
interface Box { readonly low: number; readonly q1: number; readonly median: number; readonly q3: number; readonly high: number; readonly outliers: readonly number[] }
export interface Distribution {
  readonly count: number
  readonly ignored: number
  readonly box: Box
  readonly bins: readonly Bin[]
  readonly pareto: readonly (Bin & { readonly share: number })[]
}

function quartiles(sorted: readonly number[], include: boolean): Box {
  const middle = (from: number, count: number): number => {
    const index = from + Math.floor(count / 2), b = sorted[index] ?? 0, a = sorted[index - 1] ?? b
    return count % 2 === 1 || a === b ? b : a / 2 + b / 2
  }
  const n = sorted.length, half = Math.max(1, include ? Math.ceil(n / 2) : Math.floor(n / 2))
  const q1 = middle(0, half), median = middle(0, n), q3 = middle(n - half, half), fence = 1.5 * (q3 - q1)
  let left = 0, right = n - 1
  while ((sorted[left] ?? q1) < q1 - fence) left++
  while ((sorted[right] ?? q3) > q3 + fence) right--
  return { low: sorted[left] ?? q1, q1, median, q3, high: sorted[right] ?? q3, outliers: [...sorted.slice(0, left), ...sorted.slice(right + 1)] }
}
function sturgesCount(size: number): number {
  let count = 1
  for (let covered = 1; covered < size; covered *= 2) count++
  return count
}
function cuts(low: number, high: number, count: number): readonly number[] {
  const edges: number[] = []
  for (let i = 1; i < count; i++) {
    const fraction = i / count, edge = low * (1 - fraction) + high * fraction
    if (edge > (edges.at(-1) ?? low) && edge < high) edges.push(edge)
  }
  return edges
}
export function validBins(bins: number | readonly number[]): boolean {
  if (typeof bins === 'number') return Number.isInteger(bins) && bins >= 1 && bins <= maximumBins
  return bins.length > 0 && bins.length < maximumBins && bins.every((b, i) => Number.isFinite(b) && b > (bins[i - 1] ?? -Infinity))
}
export function distributionOf(sample: readonly unknown[], options: SampleOptions = {}): Distribution | Refusal<'no_numbers' | 'invalid'> {
  const sorted = sample.flatMap((v) => typeof v === 'number' && Number.isFinite(v) ? [v] : []).sort((a, b) => a - b)
  const first = sorted[0], last = sorted.at(-1)
  if (first === undefined || last === undefined) return refuse('no_numbers', 'Select a sample with at least one finite number')
  const bins = options.bins ?? sturgesCount(sorted.length)
  if (!validBins(bins)) return refuse('invalid', 'Choose 1 to 512 bins or up to 511 increasing finite upper bounds')
  const upperBounds = typeof bins === 'number' ? cuts(first, last, bins) : bins
  let cursor = 0
  const groups = [...upperBounds, undefined].map((upper, i) => {
    const before = cursor
    while (cursor < sorted.length && (upper === undefined || (sorted[cursor] ?? Infinity) <= upper)) cursor++
    return { lower: upperBounds[i - 1], upper, count: cursor - before }
  })
  let total = 0
  const pareto = [...groups].sort((a, b) => b.count - a.count).map((bin) => {
    total += bin.count
    return { ...bin, share: total / sorted.length }
  })
  return { bins: groups, pareto, count: sorted.length, ignored: sample.length - sorted.length, box: quartiles(sorted, options.median === 'include') }
}

const label = ({ lower, upper }: Bin): string => lower === undefined ? upper === undefined ? 'All values' : '≤ ' + String(upper) : upper === undefined ? '> ' + String(lower) : '(' + String(lower) + ', ' + String(upper) + ']'
export function frequencyTable(data: NewData, kind: string, bins: number | readonly number[]): NewTable | Refusal<'no_numbers' | 'invalid'> {
  if (kind !== 'column' && kind !== 'combo') return refuse('invalid', 'Use column for frequencies or combo for a Pareto chart')
  const sample = data.kind === 'table' && data.series.length === 1 ? data.series[0] : undefined
  if (sample === undefined) return refuse('invalid', 'Choose one series of observations')
  const report = distributionOf(sample.values.values, { bins })
  if (isRefusal(report)) return report
  const rows = kind === 'column' ? report.bins : report.pareto
  const count = { name: { text: 'Frequency' }, values: { values: rows.map((bin) => bin.count) } }
  const share = { name: { text: 'Cumulative share' }, values: { format: '0.0%', values: report.pareto.map((b) => b.share) } }
  return { kind: 'table', labels: { kind: 'text', levels: [rows.map(label)] }, series: kind === 'column' ? [count] : [count, share] }
}
