import type { WatchedRange } from './watched-ranges.ts'

type Take = (watched: WatchedRange) => void
export interface Ends {
  readonly from: (watched: WatchedRange) => number
  readonly to: (watched: WatchedRange) => number
}

class Fork {
  readonly #ends: Ends
  readonly #byFrom: WatchedRange[] = []
  readonly #byTo: WatchedRange[] = []
  #isSorted = true
  #round = 0
  #fromDone = 0
  #toDone = 0
  constructor(ends: Ends) {
    this.#ends = ends
  }
  add(watched: WatchedRange): void {
    this.#byFrom.push(watched)
    this.#byTo.push(watched)
    this.#isSorted = false
  }
  over(place: number, isBefore: boolean, round: number, take: Take): void {
    const { from, to } = this.#ends
    if (!this.#isSorted) {
      this.#byFrom.sort((a, b) => from(a) - from(b))
      this.#byTo.sort((a, b) => to(b) - to(a))
      this.#isSorted = true
      this.#round = 0
    }
    if (this.#round !== round) {
      this.#round = round
      this.#fromDone = 0
      this.#toDone = 0
    }
    const list = isBefore ? this.#byFrom : this.#byTo
    let done = isBefore ? this.#fromDone : this.#toDone
    const start = done
    for (; done < list.length; done++) {
      const watched = list[done]
      if (watched === undefined || (isBefore ? from(watched) > place : to(watched) < place)) break
    }
    if (isBefore) this.#fromDone = done
    else this.#toDone = done
    for (let i = start; i < done; i++) {
      const watched = list[i]
      if (watched?.firstTime(round) === true) take(watched)
    }
  }
}
export class LineRanges {
  readonly #ends: Ends
  readonly #forks = new Map<number, Fork>()
  #levels = 0
  constructor(ends: Ends) {
    this.#ends = ends
  }
  add(watched: WatchedRange): void {
    const from = this.#ends.from(watched),
      to = this.#ends.to(watched),
      level = 31 - Math.clz32((from - 1) ^ to),
      middle = (to >> level) << level,
      fork = this.#forks.get(middle) ?? new Fork(this.#ends)
    fork.add(watched)
    this.#forks.set(middle, fork)
    this.#levels |= 1 << (31 - Math.clz32(middle & -middle))
  }
  over(place: number, round: number, take: Take): void {
    for (let level = 0; this.#levels >> level > 0; level++) {
      if (((this.#levels >> level) & 1) === 0) continue
      const middle = ((place >> (level + 1)) << (level + 1)) + (1 << level)
      this.#forks.get(middle)?.over(place, place < middle, round, take)
    }
  }
}
