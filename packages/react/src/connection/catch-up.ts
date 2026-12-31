import { Effect } from 'effect'
import { OneAtATime } from '@office/draw/editor/effect'
import type { Change } from '@office/core'
import type { Failure } from './failure.ts'
import { settled, type Work } from './page-runner.ts'
import type { Snapshot } from './wire.ts'

export class CatchUp {
  readonly #load: Work<Snapshot>
  readonly #failed: (failure: Failure) => void
  readonly #loaded: (snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]) => void
  #unanswered = new Set<number>()
  #heard: readonly Change[] = []
  #running = false
  readonly #loading = new OneAtATime()
  constructor(
    load: Work<Snapshot>,
    failed: (failure: Failure) => void,
    loaded: (snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]) => void,
  ) {
    this.#load = load
    this.#failed = failed
    this.#loaded = loaded
  }
  get running(): boolean {
    return this.#running
  }
  begin(unanswered: readonly number[]): void {
    this.stop()
    this.#unanswered = new Set(unanswered)
    this.#running = true
  }
  sent(turn: number): void {
    if (this.#running) this.#unanswered.add(turn)
  }
  heard(change: Change, turn: number | undefined): void {
    this.#heard = [...this.#heard, change]
    if (turn !== undefined) this.answered(turn)
  }
  answered(turn: number): void {
    this.#unanswered.delete(turn)
    this.look()
  }
  stop(): void {
    this.#loading.stop()
    this.#running = false
    this.#heard = []
  }
  look(): void {
    if (!this.#running || this.#loading.running || this.#unanswered.size > 0) return
    this.#loading.start(
      settled(
        Effect.map(this.#load, (snapshot) => {
          this.#take(snapshot)
        }),
      ).pipe(
        Effect.catchTag('Failure', (failure) =>
          Effect.sync(() => {
            this.stop()
            this.#failed(failure)
          }),
        ),
      ),
    )
  }
  #take(snapshot: Snapshot): void {
    if (this.#unanswered.size > 0) return
    const heard = this.#heard,
      inside = heard.filter((change) => change.revision <= snapshot.revision)
    this.#running = false
    this.#heard = []
    this.#loaded(
      snapshot,
      new Set(inside.map((change) => change.changeId)),
      heard.filter((change) => change.revision > snapshot.revision),
    )
  }
}
