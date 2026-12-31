import { Schema } from 'effect'
import { listOf, record, type LastingNumberOf, type LastingNumberSchema } from '@office/core'

export const runOf = <Name extends string>(key: LastingNumberSchema<Name>) =>
  record({ first: key, count: key, gone: Schema.optional(Schema.Literal(true)) })
export const runsOf = <Name extends string>(key: LastingNumberSchema<Name>) => listOf(runOf(key))
export interface Run<Name extends string> {
  readonly first: LastingNumberOf<Name>
  readonly count: LastingNumberOf<Name>
  readonly gone?: true | undefined
}
interface Placed<Name extends string> extends Run<Name> {
  readonly start: number
  readonly order: number
}

export interface AxisReader<Name extends string> {
  readonly length: number
  readonly untouched: boolean
  readonly runs: readonly Run<Name>[]
  readonly keyAt: (position: number) => LastingNumberOf<Name> | undefined
  readonly positionOf: (key: LastingNumberOf<Name>) => number | undefined
  readonly orderOf: (key: LastingNumberOf<Name>) => number | undefined
  readonly nearest: (key: LastingNumberOf<Name>, way: 'down' | 'up') => LastingNumberOf<Name> | undefined
}

export class Axis<Name extends string> implements AxisReader<Name> {
  readonly #of: (n: number) => LastingNumberOf<Name>
  #all: readonly Placed<Name>[] = []
  #here: readonly Placed<Name>[] = []
  #byKey: readonly Placed<Name>[] = []
  #length = 0
  #plain = false
  #changes = 0
  constructor(of: (n: number) => LastingNumberOf<Name>, runs: readonly Run<Name>[]) {
    this.#of = of
    this.#set(runs)
  }
  get length(): number {
    return this.#length
  }
  get changes(): number {
    return this.#changes
  }
  get untouched(): boolean {
    return this.#all.length === 1 && this.#all[0]?.first === 1
  }
  get runs(): readonly Run<Name>[] {
    return this.#all.map(plain)
  }

  readonly keyAt = (position: number): LastingNumberOf<Name> | undefined => {
    if (position < 1 || position > this.#length) return undefined
    const run = last(this.#here, (r) => r.start <= position)
    return run === undefined ? undefined : this.#of(run.first + position - run.start)
  }
  readonly positionOf = (key: LastingNumberOf<Name>): number | undefined => {
    if (this.#plain) return key >= 1 && key <= this.#length ? key : undefined
    const run = this.#find(key)
    return run === undefined || run.gone === true ? undefined : run.start + key - run.first
  }
  readonly orderOf = (key: LastingNumberOf<Name>): number | undefined => {
    const run = this.#find(key)
    return run === undefined ? undefined : run.order + key - run.first
  }
  readonly nearest = (key: LastingNumberOf<Name>, way: 'down' | 'up'): LastingNumberOf<Name> | undefined => {
    const run = this.#find(key)
    return run === undefined
      ? undefined
      : run.gone !== true
        ? key
        : this.keyAt(way === 'down' ? run.start : run.start - 1)
  }
  readonly exchange = (start: number, middle: number, end: number): void => {
    const groups: Run<Name>[][] = [[], [], [], []]
    for (const run of this.#all) {
      let at = run.start,
        offset = 0
      for (const [i, until] of [start, middle, end, this.#length + 2].entries()) {
        if (at >= until) continue
        const count = run.gone === true ? run.count : Math.min(until - at, run.count - offset)
        groups[i]?.push(part(run, this.#of(run.first + offset), this.#of(count)))
        offset += count
        if (offset === run.count) break
        at += count
      }
    }
    this.#set([0, 2, 1, 3].flatMap((i) => groups[i] ?? []))
  }
  readonly insert = (before: LastingNumberOf<Name>, runs: readonly Run<Name>[]): readonly Run<Name>[] => {
    const fresh = runs.filter((run) => this.#find(run.first) === undefined),
      back = runs.filter((run) => this.#find(run.first) !== undefined)
    if (back.length > 0) this.#mark(back, (r) => ({ first: r.first, count: r.count }))
    const [above, below] = this.#split(before)
    this.#set([...above, ...fresh.map(plain), ...below])
    const spare: Run<Name>[] = []
    for (let left = runs.reduce((n, run) => n + run.count, 0); left > 0;) {
      const end = this.#here.at(-1),
        run = end !== undefined && end.count === 1 ? this.#here.at(-2) : end
      if (run === undefined || end === undefined) break
      const most = run === end ? run.count - 1 : run.count,
        taken = Math.min(left, most)
      const cut = { first: this.#of(run.first + most - taken), count: this.#of(taken) }
      spare.unshift(cut)
      this.#mark([cut], () => undefined)
      left -= taken
    }
    return spare
  }
  readonly remove = (runs: readonly Run<Name>[], fill: readonly Run<Name>[], forget: boolean): void => {
    this.#mark(runs, (r) => (forget ? undefined : { first: r.first, count: r.count, gone: true }))
    const end = this.keyAt(this.#length)
    if (end === undefined) {
      this.#set([...this.#all, ...fill])
      return
    }
    const [above, below] = this.#split(end)
    this.#set([...above, ...fill.map(plain), ...below])
  }
  #find(key: number): Placed<Name> | undefined {
    const run = last(this.#byKey, (r) => r.first <= key)
    return run === undefined || key >= run.first + run.count ? undefined : run
  }
  #split(key: number): readonly [readonly Run<Name>[], readonly Run<Name>[]] {
    const at = this.#all.findIndex((r) => r.first <= key && key < r.first + r.count),
      run = this.#all[at]
    if (run === undefined) return [this.#all, []]
    const kept = key - run.first,
      above = this.#all.slice(0, at),
      below = this.#all.slice(at + 1)
    return [
      kept === 0 ? above : [...above, part(run, run.first, this.#of(kept))],
      [part(run, this.#of(key), this.#of(run.count - kept)), ...below],
    ]
  }
  #mark(runs: readonly Run<Name>[], make: (run: Run<Name>) => Run<Name> | undefined): void {
    const next: Run<Name>[] = [],
      marked = overlapping(runs)
    for (const r of this.#all) {
      const end = r.first + r.count
      let at: number = r.first
      for (const run of marked(r)) {
        const low = Math.max(at, run.first),
          high = Math.min(end, run.first + run.count)
        if (low >= high) continue
        if (low > at) next.push(part(r, this.#of(at), this.#of(low - at)))
        const made = make({ first: this.#of(low), count: this.#of(high - low) })
        if (made !== undefined) next.push(made)
        at = high
      }
      if (at < end) next.push(at === r.first ? r : part(r, this.#of(at), this.#of(end - at)))
    }
    this.#set(next)
  }
  #set(runs: readonly Run<Name>[]): void {
    this.#changes++
    const joined: Run<Name>[] = []
    for (const run of runs) {
      const before = joined.at(-1)
      if (run.count <= 0) continue
      if (before !== undefined && before.first + before.count === run.first && before.gone === run.gone)
        joined[joined.length - 1] = part(before, before.first, this.#of(before.count + run.count))
      else joined.push(run)
    }
    let start = 1,
      order = 1
    this.#all = joined.map((run) => {
      const placed = { ...plain(run), start, order }
      order += run.count
      if (run.gone !== true) start += run.count
      return placed
    })
    this.#here = this.#all.filter((run) => run.gone !== true)
    this.#length = start - 1
    this.#plain = this.#all.length === 1 && this.#all[0]?.first === 1 && this.#here.length === 1
    this.#byKey = [...this.#all].sort((a, b) => a.first - b.first)
  }
}
const part = <Name extends string>(
  run: Run<Name>,
  first: LastingNumberOf<Name>,
  count: LastingNumberOf<Name>,
): Run<Name> => (run.gone === true ? { first, count, gone: true } : { first, count })
const plain = <Name extends string>(run: Run<Name>): Run<Name> => part(run, run.first, run.count)
function last<T>(list: readonly T[], fits: (item: T) => boolean): T | undefined {
  let low = 0,
    high = list.length - 1,
    found: T | undefined
  while (low <= high) {
    const middle = (low + high) >> 1,
      item = list[middle]
    if (item !== undefined && fits(item)) {
      found = item
      low = middle + 1
    } else high = middle - 1
  }
  return found
}
interface Stretch {
  readonly first: number
  readonly count: number
}
export function overlapping<One extends Stretch>(runs: readonly One[]): (run: Stretch) => readonly One[] {
  const sorted = [...runs].sort((a, b) => a.first - b.first),
    ends: number[] = []
  for (const { first, count } of sorted) ends.push(Math.max(ends.at(-1) ?? 0, first + count))
  return ({ first, count }) => {
    let low = 0,
      high = sorted.length
    while (low < high) {
      const middle = (low + high) >> 1
      if ((ends[middle] ?? 0) > first) high = middle
      else low = middle + 1
    }
    const found: One[] = []
    for (let i = low; i < sorted.length; i++) {
      const run = sorted[i]
      if (run === undefined || run.first >= first + count) break
      if (run.first + run.count > first) found.push(run)
    }
    return found
  }
}
