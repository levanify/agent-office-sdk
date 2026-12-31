import { Effect } from 'effect'
import { begin } from '@office/draw/editor/effect'
import type { RawEdit } from '@office/core'
import type { Calls, ReplyOf } from './calls.ts'
import { isUnreached, type Failure } from './failure.ts'
import { settled } from './page-runner.ts'

export interface ServerWorkParts {
  readonly calls: Calls
  readonly id: string
  readonly connection: () => string | undefined
  readonly online: () => boolean
  readonly done: (changeId: string, reply: ReplyOf<'edit'>) => void
  readonly failed: (changeId: string, says: string, failure: Pick<Failure, 'reason' | 'message'>) => void
}
interface Job {
  readonly changeId: string
  readonly edits: readonly RawEdit[]
  readonly says: string
  readonly base: number
  readonly after: ReadonlySet<string>
  readonly moved: boolean
}
const changedMeanwhile = {
  reason: 'changed_since',
  message: 'The file changed before this could be saved. Look at it again, and do it once more',
} as const

export class ServerWork {
  readonly #parts: ServerWorkParts
  #jobs: readonly Job[] = []
  #asking: string | undefined
  constructor(parts: ServerWorkParts) {
    this.#parts = parts
  }
  get waiting(): readonly { readonly changeId: string; readonly says: string }[] {
    return this.#jobs
  }
  add(changeId: string, edits: readonly RawEdit[], says: string, base: number, unsaved: readonly string[]): void {
    this.#jobs = [
      ...this.#jobs,
      {
        changeId,
        edits,
        says,
        base,
        after: new Set([...unsaved, ...this.#jobs.map((job) => job.changeId)]),
        moved: false,
      },
    ]
    this.look()
  }
  saved(changeId: string, revision: number): void {
    this.#answered(changeId, (job) => (revision === job.base + 1 ? { base: revision } : { moved: true }))
  }
  lost(changeId: string): void {
    this.#answered(changeId, () => ({ moved: true }))
  }
  look(): void {
    const [job] = this.#jobs
    if (job === undefined || this.#asking !== undefined || job.after.size > 0) return
    if (job.moved) {
      this.#drop(job)
      this.#parts.failed(job.changeId, job.says, changedMeanwhile)
      this.lost(job.changeId)
      return
    }
    if (this.#parts.online()) begin(this.#ask(job))
  }
  stop(): void {
    this.#jobs = []
  }

  #drop(job: Job): void {
    this.#jobs = this.#jobs.filter((one) => one !== job)
  }
  #answered(changeId: string, then: (job: Job) => Partial<Job>): void {
    this.#jobs = this.#jobs.map((job) =>
      job.after.has(changeId)
        ? { ...job, ...then(job), after: new Set([...job.after].filter((id) => id !== changeId)) }
        : job,
    )
    this.look()
  }
  #ask(job: Job): Effect.Effect<void> {
    const { calls, id, connection } = this.#parts,
      { changeId, edits, base } = job
    this.#asking = changeId
    return settled(
      Effect.flatMap(calls.act('fetch', { id, what: 'outline', limit: 1 }), ({ request, seen }) =>
        calls.act('edit', { id, changeId, request, seen: [seen], baseRevision: base, edits: [...edits] }, connection()),
      ),
    ).pipe(
      Effect.match({
        onFailure: (failure) => {
          this.#asking = undefined
          if (this.#jobs.includes(job)) this.#failed(job, failure)
        },
        onSuccess: (reply) => {
          this.#asking = undefined
          if (this.#jobs.includes(job)) this.#done(job, reply)
        },
      }),
    )
  }
  #failed(job: Job, failure: Failure): void {
    const isAgain = isUnreached(failure) || ['maintenance', 'again'].includes(failure.reason)
    if (isAgain) this.look()
    if (isAgain || failure.reason === 'signed_out') return
    this.#drop(job)
    this.#parts.failed(job.changeId, job.says, failure)
    this.lost(job.changeId)
  }
  #done(job: Job, reply: ReplyOf<'edit'>): void {
    this.#drop(job)
    this.#parts.done(job.changeId, reply)
    if (reply.revision === undefined) this.lost(job.changeId)
    else this.saved(job.changeId, reply.revision)
  }
}
