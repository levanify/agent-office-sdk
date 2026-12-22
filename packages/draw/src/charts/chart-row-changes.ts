import { keptKeys, type NewTable } from './new-data.ts'
import { largest } from './largest.ts'
import type { Data, Line, RowLabels, Rows, Value } from './chart-spec.ts'
import { withFormat } from './defaults.ts'
import { movedFormats } from './formats-of-values.ts'
export const cameFrom = (before: readonly number[], now: readonly number[]): readonly (number | undefined)[] => {
  const at = new Map(before.map((key, i) => [key, i]))
  return now.map((key) => at.get(key))
}
export const keptFormat = (next: Data, before: Data | undefined, from: readonly (number | undefined)[]): Data =>
  next.format !== undefined
    ? withFormat(next)
    : before === undefined
      ? next
      : { ...next, ...movedFormats(before, next.values, from) }
const inNumbers = (values: readonly Value[]): readonly Value[] | undefined => {
  const all = values.map((v) => (typeof v === 'string' && v.trim() !== '' ? Number(v) : v))
  return all.every((v) => v === null || (typeof v === 'number' && Number.isFinite(v))) ? all : undefined
}
export function keptLabels(labels: RowLabels, before: RowLabels, from: readonly (number | undefined)[]): RowLabels {
  if (
    before.kind !== 'numbers' ||
    labels.format !== undefined ||
    labels.levels.length !== 1 ||
    labels.from !== undefined
  )
    return labels
  const values = inNumbers(labels.levels[0] ?? [])
  return values === undefined
    ? labels
    : { ...labels, kind: 'numbers', levels: [values], ...movedFormats(before, values, from, 'without words') }
}

export function labelsAfter(s: Line, before: Rows, after: Rows): Line['labels'] | 'moves' {
  const cells = s.labels?.cells
  if (cells === undefined || s.labels === undefined) return s.labels
  if (before.keys.length === after.keys.length && before.keys.every((k, i) => k === after.keys[i])) return s.labels
  if (cells.from !== undefined) return 'moves'
  const at = new Map(before.keys.map((key, i) => [key, i]))
  return { ...s.labels, cells: { texts: after.keys.map((key) => cells.texts[at.get(key) ?? -1] ?? null) } }
}
export function pointPlacement(members: readonly number[], keys: readonly number[]) {
  const places = members === keys ? undefined : new Map(members.map((key, i) => [key, keys[i]]))
  const held = <P extends { readonly key: number }>(points: readonly P[]): readonly P[] =>
    places === undefined
      ? points
      : points.flatMap((p) => {
          const key = places.get(p.key)
          return key === undefined ? [] : [{ ...p, key }]
        })
  return held
}
export function rowPlacement(rows: Rows, data: NewTable, nextKey: number) {
  const count = data.series[0]?.values.values.length ?? 0,
    { keys, next } =
      data.keys === undefined
        ? keptKeys(rows, data.labels, count, nextKey)
        : {
            keys: data.keys,
            next: largest(
              data.keys.map((k) => k + 1),
              nextKey,
            ),
          }
  return { keys, next, count }
}
