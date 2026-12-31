import { Schema } from 'effect'

export const Measured = Schema.Record(Schema.String, Schema.Finite)
export type Measured = typeof Measured.Type
export interface Difference {
  readonly what: string
  readonly before: number
  readonly after: number
  readonly spread: number
  readonly isSlower: boolean
}
const smallestShare = 0.15,
  middle = (numbers: readonly number[]): number => {
    const sorted = [...numbers].sort((a, b) => a - b),
      half = Math.floor(sorted.length / 2)
    return sorted.length % 2 === 1 ? (sorted[half] ?? 0) : ((sorted[half - 1] ?? 0) + (sorted[half] ?? 0)) / 2
  },
  spreadOf = (numbers: readonly number[]): number =>
    middle(numbers.map((n) => Math.abs(n - middle(numbers)))) / Math.max(middle(numbers), Number.MIN_VALUE)

export function differences(before: readonly Measured[], after: readonly Measured[]): readonly Difference[] {
  const all = (runs: readonly Measured[], what: string): readonly number[] => runs.flatMap((run) => run[what] ?? [])
  return Object.keys(after[0] ?? {}).flatMap((what) => {
    const old = all(before, what),
      now = all(after, what)
    if (old.length === 0) return []
    const spread = Math.max(spreadOf(old), spreadOf(now)),
      [was, is] = [Math.min(...old), Math.min(...now)]
    return [{ what, before: was, after: is, spread, isSlower: is > was * (1 + Math.max(smallestShare, 4 * spread)) }]
  })
}
export function tableOf(rows: readonly Difference[]): string {
  const change = ({ before, after }: Difference): string =>
    `${after >= before ? '+' : ''}${Math.round((after / before - 1) * 100)}%`
  return [
    '| What | Before | After | Change | Normal variation | |',
    '| --- | ---: | ---: | ---: | ---: | --- |',
    ...rows.map((row) => {
      const unit = row.what.endsWith('memory left over') ? 'MB' : 'ms',
        said = row.isSlower ? '**more than before**' : ''
      return `| ${row.what} | ${row.before.toFixed(1)} ${unit} | ${row.after.toFixed(1)} ${unit} | ${change(row)} | ${Math.round(row.spread * 100)}% | ${said} |`
    }),
  ].join('\n')
}
