import type { Value } from '../values/value.ts'
import type { Signals } from './signals.ts'

const usual = 10_000_000,
  small = 1_000
export class WorkLimit {
  readonly #signals: Signals
  #left = 0
  #together = usual
  constructor(signals: Signals) {
    this.#signals = signals
  }
  get left(): number {
    return this.#left
  }
  atMost(work = usual): void {
    this.#together = work
  }
  opens(): number {
    this.#left = Math.max(small, this.#together)
    return this.#left
  }
  closes(before: number, opened: number, isCharged: boolean): void {
    if (isCharged) this.#together -= opened - Math.max(0, this.#left)
    this.#left = before
  }
  readonly spend = (work: number): void => {
    this.#left -= work
    if (this.#left < 0) throw this.#signals.tooMuch
  }
  readonly attempt = (look: () => Value): Value | undefined => {
    const before = this.#left
    this.opens()
    try {
      return look()
    } catch (problem) {
      if (this.#signals.leavesOpen(problem)) return undefined
      throw problem
    } finally {
      this.#left = before
    }
  }
}
