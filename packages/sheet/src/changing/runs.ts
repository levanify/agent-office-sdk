import type { LastingNumberOf } from '@office/core'
import { z } from 'zod'
import { runsOf, type Axis, type AxisReader, type Run } from '../model/axis.ts'
import { ColumnKey, RowKey } from '../model/ids.ts'
import { largest } from '../values/extremes.ts'

export const RowRuns = z.lazy(() => runsOf(RowKey))
export const ColumnRuns = z.lazy(() => runsOf(ColumnKey))

export const countOf = (runs: readonly { readonly count: number }[]): number => runs.reduce((n, run) => n + run.count, 0)
export function doomed<Name extends 'RowKey' | 'ColumnKey'>(runs: readonly Run<Name>[]): (key: number) => boolean {
  const sorted = runs.map((run) => ({ from: Number(run.first), to: run.first + run.count - 1 })).sort((a, b) => a.from - b.from), least = sorted[0]?.from ?? 0, most = sorted.at(-1)?.to ?? -1
  return (key) => {
    if (key < least || key > most) return false
    let low = 0, high = sorted.length - 1
    while (low <= high) {
      const middle = (low + high) >> 1, run = sorted[middle]
      if (run === undefined || key < run.from) high = middle - 1
      else if (key > run.to) low = middle + 1
      else return true
    }
    return false
  }
}
export function below<Name extends string>(axis: Axis<Name>, runs: readonly Run<Name>[]): LastingNumberOf<Name> {
  const ends = runs.map((run) => axis.positionOf(run.first)).map((at, i) => (at ?? 0) + (runs[i]?.count ?? 0)), key = axis.keyAt(largest(ends, 1))
  if (key === undefined) throw new Error('Nothing is below those lines')
  return key
}
export function linesOf<Name extends string>(axis: AxisReader<Name>, runs: readonly Run<Name>[]): readonly (readonly [number, number])[] {
  const found: (readonly [number, number])[] = []
  let start = 1
  for (const here of axis.runs) {
    if (here.gone === true) continue
    for (const run of runs) {
      const from = Math.max(here.first, run.first), to = Math.min(here.first + here.count, run.first + run.count) - 1
      if (from <= to) found.push([start + from - here.first, start + to - here.first])
    }
    start += here.count
  }
  return found.sort(([a], [b]) => a - b)
}
