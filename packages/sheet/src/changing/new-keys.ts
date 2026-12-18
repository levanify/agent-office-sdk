import type { Context, LastingNumberOf } from '@office/core'
import type { AxisReader, Run } from '../model/axis.ts'
import { columnKey, rowKey, type ColumnKey, type RowKey } from '../model/ids.ts'

const first = 4_194_304, high32 = 4_294_967_296
function numberFrom(id: string): number {
  let low = 0x811c9dc5, high = 0x01000193
  for (let i = 0; i < id.length; i++) {
    const code = id.charCodeAt(i)
    low = Math.imul(low ^ code, 0x01000193) >>> 0
    high = Math.imul(high ^ code ^ (low >>> 13), 0x85ebca6b) >>> 0
  }
  return first + (high & 0x3ffff) * high32 + low
}
function newRun<Name extends 'RowKey' | 'ColumnKey'>(ids: Context['ids'], axis: AxisReader<Name>, count: number, key: (n: number) => LastingNumberOf<Name>): readonly Run<Name>[] {
  for (;;) {
    const start = numberFrom(ids.next())
    if (Array.from({ length: count }, (_, i) => axis.orderOf(key(start + i))).every((at) => at === undefined)) return [{ first: key(start), count: key(count) }]
  }
}
export const newRows = (ids: Context['ids'], axis: AxisReader<'RowKey'>, count: number): readonly Run<'RowKey'>[] => newRun(ids, axis, count, rowKey)
export const newColumns = (ids: Context['ids'], axis: AxisReader<'ColumnKey'>, count: number): readonly Run<'ColumnKey'>[] => newRun(ids, axis, count, columnKey)
export const rowsIn = (runs: readonly Run<'RowKey'>[]): readonly RowKey[] => runs.flatMap((run) => Array.from({ length: run.count }, (_, i) => rowKey(run.first + i)))
export const columnsIn = (runs: readonly Run<'ColumnKey'>[]): readonly ColumnKey[] => runs.flatMap((run) => Array.from({ length: run.count }, (_, i) => columnKey(run.first + i)))
function runsFrom<Name extends 'RowKey' | 'ColumnKey'>(axis: AxisReader<Name>, spans: readonly (readonly [number, number])[], key: (n: number) => LastingNumberOf<Name>): readonly Run<Name>[] {
  const found: Run<Name>[] = []
  let start = 1
  for (const run of axis.runs) {
    if (run.gone === true) continue
    for (const [from, to] of spans) {
      const low = Math.max(from, start), high = Math.min(to, start + run.count - 1)
      if (low <= high) found.push({ first: key(run.first + low - start), count: key(high - low + 1) })
    }
    start += run.count
  }
  return found
}
export const rowRuns = (axis: AxisReader<'RowKey'>, spans: readonly (readonly [number, number])[]): readonly Run<'RowKey'>[] => runsFrom(axis, spans, rowKey)
export const columnRuns = (axis: AxisReader<'ColumnKey'>, spans: readonly (readonly [number, number])[]): readonly Run<'ColumnKey'>[] => runsFrom(axis, spans, columnKey)
export const seedFrom = (ids: Context['ids']): string => numberFrom(ids.next()).toString(36)
