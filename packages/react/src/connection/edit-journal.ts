import {
  taking,
  readAs,
  StoredEdit,
  type FromBrowser,
  type ArtifactKind,
  type Lost,
  type Role,
  type Waiting,
} from '@office/core'
import { Effect, Result, Schema } from 'effect'
import { begin } from '@office/draw/editor/effect'
import type { HasMargin } from '@office/draw'
import type { FileSession } from './file-session.ts'
import { report } from './failure.ts'
import { fromPromise, type Work } from './page-runner.ts'

export interface Recovery {
  readonly service: string
  readonly organisation: string
  readonly session: string
  readonly generation: string
  readonly current: () => boolean
  readonly recheck?: Work
  readonly read: () => string | undefined
  readonly replace: (previous: string | undefined, next: string | undefined) => boolean | Promise<boolean>
}
interface File {
  readonly id: string
  readonly kind: ArtifactKind
  readonly me: { readonly id: string }
}
const batch = taking({
  changeId: Schema.String.check(Schema.isMinLength(1)),
  base: Schema.Natural,
  edits: Schema.Array(StoredEdit).check(Schema.isMinLength(1)),
  says: Schema.String,
  review: Schema.optional(taking({ reason: Schema.String, message: Schema.String })),
})
const checkpoint = taking({ version: Schema.Literal(1), scope: Schema.String, batches: Schema.Array(batch) })
type Batch = typeof batch.Type
const pending = ({ changeId, says, base, recorded }: Waiting): Batch => ({
  changeId,
  says,
  base,
  edits: [...recorded.edits],
})
const review = ({ changeId, edits, says, reason, message }: Lost): Batch => ({
  changeId,
  edits: [...edits],
  says,
  base: 0,
  review: { reason, message },
})
export const changeMessage = (waiting: Waiting): FromBrowser => ({
  kind: 'change',
  turn: waiting.turn,
  baseRevision: waiting.base,
  changeId: waiting.changeId,
  edits: waiting.recorded.edits,
  says: waiting.says,
})
type Live<Reader extends HasMargin, Writer extends Reader> = FileSession<Reader, Writer>
export class EditJournal {
  #remaining: readonly Batch[] = []
  #sent = false
  #turn = 0
  get count() {
    return this.#remaining.length
  }
  get pending() {
    return this.count > 0
  }
  committed(changeId: string): void {
    if (this.#remaining[0]?.changeId !== changeId) return
    this.#remaining = this.#remaining.slice(1)
    this.#sent = false
    this.#version = -1
  }
  refused<R extends HasMargin, W extends R>(
    live: Live<R, W>,
    why: { readonly refused: string; readonly message: string },
  ): void {
    const [first] = this.#remaining
    if (first === undefined) return
    for (const item of this.#remaining) live.steps.lost(item.changeId)
    if (why.refused === 'not_allowed') {
      this.#stopped = true
    } else
      for (const item of this.#remaining) {
        live.restoreReview({
          turn: --this.#turn,
          changeId: item.changeId,
          edits: item.edits,
          says: item.says,
          reason: item === first ? why.refused : 'changed_since',
          message: item === first ? why.message : 'An earlier batch needs review',
        })
      }
    this.#remaining = []
    this.#sent = false
    this.#version = -1
  }
  readonly #store: Recovery
  readonly #file: File
  #scope: string | undefined
  #text: string | undefined
  #version = -1
  #review: readonly Lost[] = []
  #stopped = false
  #writing = 0
  #failed = false
  #dismissed = false
  get writing() {
    return this.#writing
  }
  get stored() {
    return !this.#stopped && !this.#dismissed && this.#writing === 0 && this.#text !== undefined
  }
  dismiss() {
    this.#dismissed = true
  }
  constructor(store: Recovery, file: File) {
    this.#store = store
    this.#file = file
  }
  #key(role: Role, generation: string | undefined): string | undefined {
    const { service, organisation, session, generation: expected, current } = this.#store
    const { id, kind, me } = this.#file
    if (
      !current() ||
      role === 'viewer' ||
      expected !== generation ||
      expected === '' ||
      service === '' ||
      organisation === '' ||
      session === '' ||
      id === '' ||
      me.id === ''
    )
      return undefined
    return JSON.stringify([service, organisation, session, me.id, generation, id, kind, role])
  }
  update<R extends HasMargin, W extends R>(
    live: Live<R, W>,
    greeted: boolean,
    generation: string | undefined,
    changed: () => void,
  ): string | undefined {
    const connected = greeted && live.state === 'connected' && !live.catchUp.running
    if (!connected) this.#sent = false
    if (this.#scope === undefined && (!connected || this.#stopped)) return undefined
    try {
      const key = this.#key(live.may, generation)
      if (key === undefined || (this.#scope !== undefined && key !== this.#scope)) {
        this.#remaining = []
        if (this.#scope !== undefined) {
          for (const item of [...live.copy.waiting].reverse()) {
            live.steps.lost(item.changeId)
            live.copy.refused(item.turn, { refused: 'not_allowed', message: 'The current session has ended' })
            live.catchUp.answered(item.turn)
          }
          for (const item of live.lost) live.dismissLost(String(item.turn))
        }
        return this.#stopped ? undefined : this.#stop()
      }
      if (this.#stopped) return undefined
      if (this.#failed) {
        this.#failed = false
        return this.#stop()
      }
      if (this.#scope === undefined) {
        this.#scope = key
        this.#text = this.#store.read()
        if (this.#text !== undefined) {
          const parsed = readAs(checkpoint, JSON.parse(this.#text))
          if (Result.isFailure(parsed) || parsed.success.scope !== key) return this.#stop()
          const { batches } = parsed.success
          if (
            batches.some((b) => !b.changeId.startsWith(this.#store.generation + '-')) ||
            new Set(batches.map((b) => b.changeId)).size !== batches.length
          )
            return this.#stop()
          for (const { changeId, edits, says, review } of batches)
            if (review !== undefined) live.restoreReview({ turn: --this.#turn, changeId, edits, says, ...review })
          this.#remaining = batches.filter((b) => b.review === undefined)
          for (const item of this.#remaining) live.steps.sent(item.changeId)
        }
      }
      const first = this.#remaining[0]
      if (first !== undefined && connected && !this.#sent) {
        this.#sent = true
        live.line.send({
          kind: 'change',
          turn: 0,
          changeId: first.changeId,
          baseRevision: first.base,
          edits: first.edits,
          says: first.says,
        })
      }
      const { version, waiting } = live.copy,
        lost = live.lost
      if (version === this.#version && lost === this.#review) return undefined
      this.#version = version
      this.#review = lost
      const batches = [...lost.map(review), ...this.#remaining, ...waiting.map(pending)]
      const next = batches.length === 0 ? undefined : JSON.stringify({ version: 1, scope: key, batches })
      if (this.#text !== next) {
        this.#dismissed = false
        const before = this.#text
        this.#text = next
        const saving = this.#store.replace(before, next)
        if (saving === false) return this.#stop()
        if (saving !== true) {
          this.#writing++
          begin(
            fromPromise(() => saving).pipe(
              Effect.catchTag('Failure', () => Effect.succeed(false)),
              Effect.map((isKept) => {
                this.#writing--
                if (!isKept) this.#failed = true
                if (live.life.open) changed()
              }),
            ),
          )
        }
      }
      return undefined
    } catch (error) {
      return report(error, () => this.#stop())
    }
  }
  #stop(): string {
    this.#stopped = true
    return 'Local recovery is unavailable. Keep this file open until your changes are saved.'
  }
}
