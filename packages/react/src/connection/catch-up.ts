import type { Change } from '@office/core'
import { report, type Failure } from './failure.ts'
import type { Snapshot } from './wire.ts'

export class CatchUp {
  readonly #load: () => Promise<Snapshot>
  readonly #failed: (failure: Failure) => void
  readonly #loaded: (snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]) => void
  #unanswered = new Set<number>()
  #heard: readonly Change[] = []
  #round = 0
  #running = false
  #loading = false
  constructor(load: () => Promise<Snapshot>, failed: (failure: Failure) => void, loaded: (snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]) => void) {
    this.#load = load
    this.#failed = failed
    this.#loaded = loaded
  }
  get running(): boolean { return this.#running }
  begin(unanswered: readonly number[]): void {
    this.stop()
    this.#unanswered = new Set(unanswered)
    this.#running = true
  }
  sent(turn: number): void { if (this.#running) this.#unanswered.add(turn) }
  heard(change: Change, turn: number | undefined): void {
    this.#heard = [...this.#heard, change]
    if (turn !== undefined) this.answered(turn)
  }
  answered(turn: number): void { this.#unanswered.delete(turn); this.look() }
  stop(): void { this.#round++; this.#running = false; this.#loading = false; this.#heard = [] }
  look(): void {
    if (!this.#running || this.#loading || this.#unanswered.size > 0) return
    this.#loading = true
    const round = this.#round
    this.#load().then((snapshot) => {
      if (this.#round !== round) return
      this.#loading = false
      if (this.#unanswered.size > 0) return
      const heard = this.#heard, inside = heard.filter((change) => change.revision <= snapshot.revision)
      this.stop()
      this.#loaded(snapshot, new Set(inside.map((change) => change.changeId)), heard.filter((change) => change.revision > snapshot.revision))
    }).catch((error: unknown) => { if (this.#round === round) this.stop(); report(error, this.#failed) })
  }
}
