import { z } from 'zod'
import { listOf, record, type LastingNumberOf, type LastingNumberSchema } from '@office/core'

export const runOf = <Name extends string>(key: LastingNumberSchema<Name>) => record({ first: key, count: key })
export const runsOf = <Name extends string>(key: LastingNumberSchema<Name>) => listOf(runOf(key))
export interface Run<Name extends string> { readonly first: LastingNumberOf<Name>; readonly count: LastingNumberOf<Name> }
interface Placed<Name extends string> extends Run<Name> { readonly start: number }

export interface AxisReader<Name extends string> {
  readonly length: number
  readonly untouched: boolean
  readonly runs: readonly Run<Name>[]
  readonly keyAt: (position: number) => LastingNumberOf<Name> | undefined
  readonly positionOf: (key: LastingNumberOf<Name>) => number | undefined
}

export class Axis<Name extends string> implements AxisReader<Name> {
  readonly #of: (n: number) => LastingNumberOf<Name>
  #runs: readonly Placed<Name>[] = []
  #byKey: readonly Placed<Name>[] = []
  #length = 0
  constructor(of: (n: number) => LastingNumberOf<Name>, runs: readonly Run<Name>[]) {
    this.#of = of
    this.#set(runs)
  }
  get length(): number { return this.#length }
  get untouched(): boolean { return this.#runs.length === 1 && this.#runs[0]?.first === 1 }
  get runs(): readonly Run<Name>[] { return this.#runs.map(({ first, count }) => ({ first, count })) }

  keyAt(position: number): LastingNumberOf<Name> | undefined {
    if (position < 1 || position > this.#length) return undefined
    const run = last(this.#runs, (r) => r.start <= position)
    return run === undefined ? undefined : this.#of(run.first + position - run.start)
  }
  readonly positionOf = (key: LastingNumberOf<Name>): number | undefined => {
    const run = last(this.#byKey, (r) => r.first <= key)
    return run === undefined || key >= run.first + run.count ? undefined : run.start + key - run.first
  }
  readonly insert = (before: number, runs: readonly Run<Name>[]): void => {
    const [above, below] = this.#split(before)
    this.#set([...above, ...runs, ...below])
  }
  remove(from: number, count: number): readonly Run<Name>[] {
    const [above, rest] = this.#split(from), removed = new Axis(this.#of, rest).#split(count + 1)
    this.#set([...above, ...removed[1]])
    return removed[0]
  }
  #split(at: number): readonly [readonly Run<Name>[], readonly Run<Name>[]] {
    const above: Run<Name>[] = [], below: Run<Name>[] = []
    for (const { first, count, start } of this.#runs) {
      const kept = Math.max(0, Math.min(count, at - start))
      if (kept > 0) above.push({ first, count: this.#of(kept) })
      if (kept < count) below.push({ first: this.#of(first + kept), count: this.#of(count - kept) })
    }
    return [above, below]
  }
  #set(runs: readonly Run<Name>[]): void {
    const joined: Run<Name>[] = []
    for (const run of runs) {
      const before = joined.at(-1)
      if (run.count <= 0) continue
      if (before !== undefined && before.first + before.count === run.first) joined[joined.length - 1] = { first: before.first, count: this.#of(before.count + run.count) }
      else joined.push(run)
    }
    let start = 1
    this.#runs = joined.map((run) => { const placed = { ...run, start }; start += run.count; return placed })
    this.#length = start - 1
    this.#byKey = [...this.#runs].sort((a, b) => a.first - b.first)
  }
}
function last<T>(list: readonly T[], fits: (item: T) => boolean): T | undefined {
  let low = 0, high = list.length - 1, found: T | undefined
  while (low <= high) {
    const middle = (low + high) >> 1, item = list[middle]
    if (item !== undefined && fits(item)) { found = item; low = middle + 1 } else high = middle - 1
  }
  return found
}
export const Count = z.number().int().positive()
