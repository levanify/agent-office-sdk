import type { LineSize } from '../model/sheet-parts.ts'

export interface LineSizes { readonly at: number; readonly size: number }
export const pixel = 0.75
export function sizedLines<Key>(all: ReadonlyMap<Key, LineSize>, positionOf: (key: Key) => number | undefined, pointsOf: (size: LineSize) => number): readonly LineSizes[] {
  const found: LineSizes[] = []
  for (const [key, size] of all) {
    const at = positionOf(key)
    if (at !== undefined) found.push({ at, size: size.hidden ? 0 : pointsOf(size) })
  }
  return found
}

export class Lines {
  readonly length: number
  readonly usual: number
  readonly #at: readonly number[]
  readonly #size: readonly number[]
  readonly #start: readonly number[]
  readonly #next: Int32Array
  constructor(length: number, usual: number, others: readonly LineSizes[]) {
    this.length = length
    this.usual = usual
    const sorted = others.filter((o) => o.size !== usual && o.at >= 1 && o.at <= length).sort((a, b) => a.at - b.at), starts: number[] = []
    let extra = 0
    for (const { at, size } of sorted) { starts.push((at - 1) * usual + extra); extra += size - usual }
    this.#at = sorted.map((o) => o.at)
    this.#size = sorted.map((o) => o.size)
    this.#start = starts
    this.#next = new Int32Array(sorted.length)
    for (let i = sorted.length - 1; i >= 0; i--) this.#next[i] = sorted[i + 1]?.at === (sorted[i]?.at ?? 0) + 1 && (sorted[i + 1]?.size ?? 0) <= 0 ? this.#next[i + 1] ?? i + 1 : i + 1
  }
  get total(): number { return this.start(this.length + 1) }
  readonly size = (position: number): number => {
    const i = last(this.#at, position)
    return this.#at[i] === position ? this.#size[i] ?? this.usual : this.usual
  }
  readonly start = (position: number): number => {
    const i = last(this.#at, position), at = this.#at[i], start = this.#start[i]
    if (at === undefined || start === undefined) return (position - 1) * this.usual
    return at === position ? start : start + (this.#size[i] ?? 0) + (position - at - 1) * this.usual
  }
  readonly end = (position: number): number => this.start(position) + this.size(position)
  readonly hidden = (position: number): boolean => this.size(position) <= 0
  readonly at = (offset: number): number => {
    if (offset <= 0) return this.shownFrom(1)
    const i = last(this.#start, offset), at = this.#at[i], start = this.#start[i]
    if (at !== undefined && start !== undefined && offset < start + (this.#size[i] ?? 0)) return at
    const from = at === undefined ? 1 : at + 1, begins = at === undefined || start === undefined ? 0 : start + (this.#size[i] ?? 0)
    if (this.usual <= 0) return Math.min(this.length, at ?? this.length)
    return Math.max(1, Math.min(this.length, from + Math.floor((offset - begins) / this.usual + 1e-9)))
  }
  readonly shownFrom = (position: number): number => {
    const at = Math.max(1, position), i = last(this.#at, at)
    if (this.#at[i] !== at || (this.#size[i] ?? 0) > 0) return at
    const next = this.#next[i] ?? i + 1, after = (this.#at[next - 1] ?? at) + 1
    return Math.min(this.length, after)
  }
  readonly between = (from: number, to: number): readonly number[] => {
    const found: number[] = []
    if (to <= from) return found
    let at = this.at(from), start = this.start(at), i = last(this.#at, at - 1) + 1
    while (at <= this.length && start < to - 1e-6) {
      const own = this.#at[i] === at, size = own ? this.#size[i] ?? 0 : this.usual
      if (own && size <= 0) { i = this.#next[i] ?? i + 1; at = (this.#at[i - 1] ?? at) + 1; continue }
      if (size <= 0) break
      found.push(at)
      start += size
      at++
      if (own) i++
    }
    return found
  }
}
function last(list: readonly number[], value: number): number {
  let low = 0, high = list.length - 1
  while (low <= high) {
    const middle = (low + high) >> 1
    if ((list[middle] ?? Infinity) <= value) low = middle + 1; else high = middle - 1
  }
  return high
}
