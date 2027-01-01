import type { LastingNumberOf } from '@office/core'
import { Schema } from 'effect'
import { overlapping, runsOf, type Axis, type AxisReader, type Run } from '../model/axis.ts'
import { ColumnKey, RowKey } from '../model/ids.ts'
import { largest } from '../model/extremes.ts'

export const RowRuns = Schema.suspend(() => runsOf(RowKey))
export const ColumnRuns = Schema.suspend(() => runsOf(ColumnKey))

export const countOf = (runs: readonly { readonly count: number }[]): number =>
  runs.reduce((n, run) => n + run.count, 0)
export function doomed(runs: readonly { readonly first: number; readonly count: number }[]): (key: number) => boolean {
  const near = overlapping(runs)
  return (key) => near({ first: key, count: 1 }).length > 0
}
export function below<Name extends string>(axis: Axis<Name>, runs: readonly Run<Name>[]): LastingNumberOf<Name> {
  const ends = runs.map((run) => axis.positionOf(run.first)).map((at, i) => (at ?? 0) + (runs[i]?.count ?? 0)),
    key = axis.keyAt(largest(ends, 1))
  if (key === undefined) throw new Error('Nothing is below those lines')
  return key
}
export function linesOf<Name extends string>(
  axis: AxisReader<Name>,
  runs: readonly Run<Name>[],
): readonly (readonly [number, number])[] {
  const found: (readonly [number, number])[] = [],
    near = overlapping(runs)
  let start = 1
  for (const here of axis.runs) {
    if (here.gone === true) continue
    for (const run of near(here)) {
      const from = Math.max(here.first, run.first),
        to = Math.min(here.first + here.count, run.first + run.count) - 1
      if (from <= to) found.push([start + from - here.first, start + to - here.first])
    }
    start += here.count
  }
  return found.sort(([a], [b]) => a - b)
}
