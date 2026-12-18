import type { ReplyOf } from './calls.ts'
import { Failure, failureFrom, report } from './failure.ts'

export interface OwnStepsParts {
  readonly settled: () => Promise<void>
  readonly undo: (change: string) => Promise<ReplyOf<'undo'>>
  readonly tell: (message: string) => void
  readonly toReview: (address: string) => void
  readonly toApprove: (address: string | undefined, left: () => void, after?: () => void) => void
  readonly changed: () => void
}

export class OwnSteps {
  readonly #parts: OwnStepsParts
  readonly #mine = new Set<string>()
  #done: readonly string[] = []
  #undone: readonly string[] = []
  #queue: Promise<void> = Promise.resolve()
  #running = 0
  constructor(parts: OwnStepsParts) { this.#parts = parts }
  get canUndo(): boolean { return this.#done.length + this.#mine.size > this.#running }
  get canRedo(): boolean { return this.#undone.length > 0 }

  sent(changeId: string): void { this.#mine.add(changeId); this.#undone = [] }
  lost(changeId: string): void { this.#mine.delete(changeId) }
  saved(changeId: string, change: string): void { if (this.#mine.delete(changeId)) this.#done = [...this.#done, change] }
  readonly undo = (): Promise<void> => this.#inTurn(async () => {
    const change = this.#done.at(-1)
    if (change === undefined) return
    this.#done = this.#done.slice(0, -1)
    const back = await this.#takeBack(change, 'undo')
    if (back === 'kept') this.#done = [...this.#done, change]
    else if (back !== undefined) this.#undone = [...this.#undone, back.change]
  })
  readonly redo = (): Promise<void> => this.#inTurn(async () => {
    const change = this.#undone.at(-1)
    if (change === undefined) return
    this.#undone = this.#undone.slice(0, -1)
    const back = await this.#takeBack(change, 'redo')
    if (back === 'kept') this.#undone = [...this.#undone, change]
    else if (back !== undefined) this.#done = [...this.#done, back.change]
  })

  #inTurn(step: () => Promise<void>): Promise<void> {
    this.#running++
    this.#parts.changed()
    const turn = this.#queue.then(this.#parts.settled).then(step).finally(() => { this.#running--; this.#parts.changed() })
    this.#queue = turn
    return turn
  }
  async #takeBack(change: string, what: 'undo' | 'redo'): Promise<{ readonly change: string } | 'kept' | undefined> {
    const reply = await this.#parts.undo(change).catch((error: unknown) => {
      report(error, (failure) => { this.#parts.tell(`Could not ${what} this. ${failure.message}`) })
      return failureFrom(error)
    })
    if (reply instanceof Failure) return reply.reason === 'offline' || reply.reason === 'maintenance' ? 'kept' : undefined
    if (reply.status === 'done' && reply.change !== undefined) return { change: reply.change }
    if (reply.reviewUrl !== undefined) { this.#parts.toReview(reply.reviewUrl); return undefined }
    return new Promise((go) => { this.#parts.toApprove(reply.approvalUrl, () => { go('kept') }, () => { go(undefined) }) })
  }
}
