import type { ReplyOf } from './calls.ts'
import { Failure, failureFrom, report } from './failure.ts'

export interface OwnStepsParts {
  readonly undo: (change: string) => Promise<ReplyOf<'undo'>>
  readonly tell: (message: string) => void
  readonly toReview: (address: string) => void
  readonly toApprove: (address: string | undefined, left: () => void) => void
  readonly changed: () => void
}
class Step {
  readonly turn: number
  readonly changeId: string
  readonly scope: string | undefined
  #change: string | undefined
  #stands = true
  #isKnown = false
  #whenKnown: readonly (() => void)[] = []
  constructor(turn: number, changeId: string, scope: string | undefined) {
    this.turn = turn
    this.changeId = changeId
    this.scope = scope
  }
  get change(): string | undefined {
    return this.#change
  }
  get stands(): boolean {
    return this.#stands
  }
  readonly known = (): Promise<void> =>
    this.#isKnown
      ? Promise.resolve()
      : new Promise((go) => {
          this.#whenKnown = [...this.#whenKnown, go]
        })
  answered(change: string | undefined): void {
    const go = this.#whenKnown
    this.#change = change
    this.#isKnown = true
    this.#whenKnown = []
    for (const each of go) each()
  }
  becomes(change: string, stands: boolean): void {
    this.#change = change
    this.#stands = stands
  }
}
type Way = 'undo' | 'redo'
const mayWorkLater: ReadonlySet<string> = new Set(['offline', 'maintenance', 'signed_out'])

export class OwnSteps {
  readonly #parts: OwnStepsParts
  readonly #waiting = new Map<string, Step>()
  #turn = 0
  #done: readonly Step[] = []
  #undone: readonly Step[] = []
  #queue: Promise<void> = Promise.resolve()
  #running = 0
  constructor(parts: OwnStepsParts) {
    this.#parts = parts
  }
  get canUndo(): boolean {
    return this.#done.length > 0
  }
  get canRedo(): boolean {
    return this.#undone.length > 0
  }
  get running(): number {
    return this.#running
  }

  sent(changeId: string, scope?: string): void {
    const step = new Step(++this.#turn, changeId, scope)
    this.#waiting.set(changeId, step)
    this.#done = [...this.#done, step]
    this.#undone = []
  }
  lost(changeId: string): void {
    const step = this.#waiting.get(changeId)
    if (step === undefined) return
    this.#remove(step)
    this.#known(step, undefined)
  }
  saved(changeId: string, change: string): void {
    const step = this.#waiting.get(changeId)
    if (step !== undefined) this.#known(step, change)
  }
  readonly undo = (): Promise<void> => this.#undo(this.#done.at(-1))
  undoFor(scope: string): (() => Promise<void>) | undefined {
    const step = this.#done.findLast((s) => s.scope === scope)
    if (step === undefined || step.change === undefined || this.#running > 0) return undefined
    const saved = step.change
    return () =>
      this.#running === 0 && this.#done.includes(step) && step.change === saved ? this.#undo(step) : Promise.resolve()
  }
  #undo(step: Step | undefined): Promise<void> {
    if (step === undefined) return Promise.resolve()
    this.#done = this.#done.filter((s) => s !== step)
    this.#undone = [...this.#undone, step]
    return this.#inTurn(step, 'undo')
  }
  readonly redo = (): Promise<void> => {
    const step = this.#undone.at(-1)
    if (step === undefined) return Promise.resolve()
    this.#undone = this.#undone.slice(0, -1)
    this.#done = [...this.#done, step]
    return this.#inTurn(step, 'redo')
  }

  #known(step: Step, change: string | undefined): void {
    this.#waiting.delete(step.changeId)
    step.answered(change)
  }
  #remove(step: Step): void {
    this.#done = this.#done.filter((s) => s !== step)
    this.#undone = this.#undone.filter((s) => s !== step)
  }
  #putBack(step: Step): void {
    this.#remove(step)
    if (step.stands) this.#done = [...this.#done, step].sort((a, b) => a.turn - b.turn)
    else this.#undone = [...this.#undone, step].sort((a, b) => b.turn - a.turn)
  }
  #inTurn(step: Step, way: Way): Promise<void> {
    this.#running++
    this.#parts.changed()
    const turn = this.#queue
      .then(step.known)
      .then(() => this.#take(step, way))
      .finally(() => {
        this.#running--
        this.#parts.changed()
      })
    this.#queue = turn
    return turn
  }
  async #take(step: Step, way: Way): Promise<void> {
    const { change } = step
    if (change === undefined || step.stands !== (way === 'undo')) return
    const reply = await this.#parts.undo(change).catch((error: unknown) => {
      report(error, (failure) => {
        this.#parts.tell(`Could not ${way} this. ${failure.message}`)
      })
      return failureFrom(error)
    })
    if (reply instanceof Failure) {
      if (mayWorkLater.has(reply.reason)) this.#putBack(step)
      else this.#remove(step)
      return
    }
    if (reply.status === 'done' && reply.change !== undefined) {
      step.becomes(reply.change, way === 'redo')
      return
    }
    this.#remove(step)
    if (reply.reviewUrl !== undefined) this.#parts.toReview(reply.reviewUrl)
    else
      this.#parts.toApprove(reply.approvalUrl, () => {
        this.#putBack(step)
        this.#parts.changed()
      })
  }
}
