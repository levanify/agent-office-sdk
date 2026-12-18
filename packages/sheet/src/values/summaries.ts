import type { ErrorValue, Scalar } from '../model/cell.ts'
import { ascending, deviation, mean, percentile, total, variance, type Numbers } from './samples.ts'
import { failures, isFailure } from './value.ts'

const most = (numbers: Numbers): number => numbers.length === 0 ? 0 : numbers.reduce((a, b) => Math.max(a, b))
const least = (numbers: Numbers): number => numbers.length === 0 ? 0 : numbers.reduce((a, b) => Math.min(a, b))
const product = (numbers: Numbers): number => numbers.length === 0 ? 0 : numbers.reduce((a, b) => a * b)
function commonest(numbers: Numbers): number | ErrorValue {
  const counts = new Map<number, number>()
  for (const n of numbers) counts.set(n, (counts.get(n) ?? 0) + 1)
  const [first] = [...counts].sort(([, a], [, b]) => b - a)
  return first === undefined || first[1] < 2 ? failures.missing : first[0]
}
const summaries: ReadonlyMap<number, (numbers: Numbers) => number | ErrorValue> = new Map([
  [1, (n) => n.length === 0 ? failures.zero : mean(n)], [4, most], [5, least], [6, product], [7, (n) => deviation(n, 'sample')], [8, (n) => deviation(n, 'population')], [9, total],
  [10, (n) => variance(n, 'sample')], [11, (n) => variance(n, 'population')], [12, (n) => percentile(ascending(n), 0.5)], [13, commonest],
])
export function summaryOf(which: number, values: readonly Scalar[]): number | ErrorValue {
  if (which === 2) return values.filter((v) => typeof v === 'number').length
  if (which === 3) return values.length
  return values.find(isFailure) ?? summaries.get(which)?.(values.filter((v) => typeof v === 'number')) ?? failures.value
}
function betweenEnds(sorted: Numbers, part: number): number | ErrorValue {
  const at = part * (sorted.length + 1), below = Math.floor(at), low = sorted[below - 1], high = sorted[below]
  return sorted.length === 0 || part <= 0 || part >= 1 || low === undefined || high === undefined && at > below ? failures.number : at === below ? low : low + ((high ?? low) - low) * (at - below)
}
export function placeOf(which: number, values: readonly Scalar[], k: number): number | ErrorValue {
  const problem = values.find(isFailure)
  if (problem !== undefined) return problem
  const sorted = ascending(values.filter((v) => typeof v === 'number')), place = Math.ceil(k), quarter = Math.trunc(k)
  switch (which) {
    case 14: return place < 1 ? failures.number : sorted[sorted.length - place] ?? failures.number
    case 15: return place < 1 ? failures.number : sorted[place - 1] ?? failures.number
    case 16: return percentile(sorted, k)
    case 17: return percentile(sorted, quarter / 4)
    case 18: return betweenEnds(sorted, k)
    case 19: return quarter < 1 || quarter > 3 ? failures.number : betweenEnds(sorted, quarter / 4)
    default: return failures.value
  }
}
