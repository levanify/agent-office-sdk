import { Schema } from 'effect'
import { Amount } from '@office/core'
import { backIn, same } from './same.ts'
import type { Swap } from './step.ts'
const readAmount = Schema.decodeUnknownSync(Amount)

export interface ListKind<T extends object> {
  readonly key: (item: T) => string
  readonly read: (value: unknown) => T
}

export function swapsBack<T extends object>(
  wasAll: readonly T[],
  isAll: readonly T[],
  { key }: ListKind<T>,
): readonly Swap<T>[] {
  const shorter = Math.min(wasAll.length, isAll.length)
  let start = 0
  while (start < shorter && wasAll[start] === isAll[start]) start++
  let ending = 0
  while (ending < shorter - start && wasAll[wasAll.length - 1 - ending] === isAll[isAll.length - 1 - ending]) ending++
  const before = wasAll.slice(start, wasAll.length - ending),
    after = isAll.slice(start, isAll.length - ending)
  const now = new Map(after.map((item) => [key(item), item])),
    old = new Map(before.map((item) => [key(item), item]))
  const added = after.filter((item) => !old.has(key(item))).map((from): Swap<T> => ({ from }))
  const changed = before.flatMap((to): readonly Swap<T>[] => {
    const from = now.get(key(to))
    return from === undefined || from === to || same(from, to) ? [] : [{ from, to }]
  })
  const gone = before.flatMap((to, at): readonly Swap<T>[] =>
    now.has(key(to)) ? [] : [{ to, at: readAmount(start + at) }],
  )
  return [...added, ...changed, ...gone]
}
export function withSwaps<T extends object>(
  list: readonly T[],
  swaps: readonly Swap<T>[],
  { key, read }: ListKind<T>,
): readonly T[] {
  const out = new Set(swaps.flatMap((s) => (s.from !== undefined && s.to === undefined ? [key(s.from)] : [])))
  const changed = new Map(
    swaps.flatMap((s): readonly (readonly [string, { readonly from: T; readonly to: T }])[] =>
      s.from !== undefined && s.to !== undefined ? [[key(s.from), { from: s.from, to: s.to }]] : [],
    ),
  )
  const left = out.size === 0 ? [...list] : list.filter((item) => !out.has(key(item)))
  const next =
    changed.size === 0
      ? left
      : left.map((item) => {
          const swap = changed.get(key(item))
          return swap === undefined ? item : backIn(item, swap.from, swap.to, read)
        })
  for (const { from, to, at } of swaps)
    if (from === undefined && to !== undefined && !next.some((item) => key(item) === key(to)))
      next.splice(Math.min(at ?? next.length, next.length), 0, to)
  return next
}
