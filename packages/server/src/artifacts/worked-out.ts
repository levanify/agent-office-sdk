import { Effect } from 'effect'
import type { Trouble } from './trouble.ts'
import { NeedsWorker } from './signals.ts'
import { isRefusal, type Refusal } from '@office/core'
import { freshId } from '../store/together/transaction.ts'
import type { Apart, Gathered } from './requested-files.ts'
import type { TaskName, Workshop } from './workbench.ts'
type Results = { readonly [K in TaskName]: Map<string, Apart<K> | Refusal> }
export class WorkedOut {
  readonly newDraft = freshId('d')
  readonly #workshop: Workshop
  readonly #results: Results = {
    begin: new Map(),
    pdfFiles: new Map(),
    mergeFiles: new Map(),
    save: new Map(),
    send: new Map(),
    read: new Map(),
    compare: new Map(),
    compareFiles: new Map(),
    entries: new Map(),
    links: new Map(),
    cites: new Map(),
    whoWrote: new Map(),
    cellHistory: new Map(),
    marks: new Map(),
    write: new Map(),
    pdf: new Map(),
    picture: new Map(),
    view: new Map(),
    password: new Map(),
    signatures: new Map(),
    countPages: new Map(),
    cut: new Map(),
    comeBack: new Map(),
    calculate: new Map(),
    goBack: new Map(),
  }
  constructor(workshop: Workshop) {
    this.#workshop = workshop
  }
  done<K extends TaskName>(name: K, which: string): Apart<K> | Refusal | undefined {
    return this.#results[name].get(which)
  }
  of<K extends TaskName>(
    name: K,
    which: string,
    gather: () => Effect.Effect<Gathered<K> | Refusal, Trouble>,
    whose: readonly string[],
  ): Effect.Effect<Apart<K> | Refusal, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const results = this.#results[name],
        there = results.get(which)
      if (there !== undefined) return there
      const gathered = yield* gather()
      if (isRefusal(gathered)) return gathered
      const { takes, revision } = gathered
      return yield* new NeedsWorker({
        go: Effect.gen({ self: this }, function* () {
          const made = yield* this.#workshop.run(name, takes, whose)
          results.set(which, isRefusal(made) ? made : { made, revision })
        }),
      })
    })
  }
}
