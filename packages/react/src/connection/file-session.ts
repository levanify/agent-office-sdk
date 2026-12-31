import { Effect } from 'effect'
import { unsavedWork } from './unsaved-work.ts'
import {
  atLeast,
  contractVersion,
  LocalCopy,
  type ArtifactKind,
  type Change,
  type FromServer,
  type LineState,
  type Lost,
  type PersonHere,
  type Role,
} from '@office/core'
import { Drafts, Lifetime, type Kept } from '@office/draw/editor'
import { begin } from '@office/draw/editor/effect'
import type { HasMargin } from '@office/draw'
import { EditJournal, changeMessage } from './edit-journal.ts'
import { CatchUp } from './catch-up.ts'
import { endedBy, isPassing, type Failure } from './failure.ts'
import { Holds } from './holds.ts'
import { localGuard } from './local-guard.ts'
import { LiveLine } from './live-line.ts'
import { checkedTicket } from './recovery-policy.ts'
import { OwnSteps } from './own-steps.ts'
import { settled } from './page-runner.ts'
import { ServerWork } from './server-work.ts'
import type { Snapshot, Wire } from './wire.ts'
import type { Activity, Ended, FileParts } from './work-host.ts'
const longestDoubt = 1_500
export class FileSession<Reader extends HasMargin, Writer extends Reader> {
  readonly #activity: Activity
  readonly #parts: FileParts<Reader, Writer, ArtifactKind>
  readonly #wire: Wire
  readonly life = new Lifetime()
  readonly copy: LocalCopy<Reader, Writer>
  readonly journal: EditJournal | undefined
  readonly line: LiveLine
  readonly holds: Holds
  readonly steps: OwnSteps
  readonly catchUp: CatchUp
  readonly drafts: Drafts
  readonly work: ServerWork
  #acknowledged = 0
  #state: LineState = 'connecting'
  #ended: Exclude<Ended, 'checking'> | 'too_large' | undefined
  #isHidden = false
  #doubt: object | undefined
  #title: string
  #role: Role
  #isSigned: boolean
  #people: readonly PersonHere[] = []
  #connection: string | undefined
  #lastConnection: string | undefined
  #lost: readonly Lost[] = []
  #kept: readonly Kept[]

  constructor(parts: FileParts<Reader, Writer, ArtifactKind>, activity: Activity) {
    this.#activity = activity
    this.#parts = parts
    this.journal = parts.recovery === undefined ? undefined : new EditJournal(parts.recovery, parts)
    this.#wire = parts.wire
    this.#title = parts.snapshot.title
    this.#role = parts.snapshot.role
    this.#isSigned = parts.snapshot.signed
    this.#kept = parts.kept
    const guard = localGuard(parts.me.id, () => this.may)
    this.copy = new LocalCopy(parts.type, parts.snapshot.bytes, parts.snapshot.revision, guard)
    this.catchUp = new CatchUp(
      this.#wire.snapshot(parts.id),
      (failure) => this.#failed(failure),
      (snapshot, saved, later) => this.#reload(snapshot, saved, later),
    )
    this.steps = new OwnSteps({
      undo: (change) =>
        Effect.map(this.#wire.calls.act('undo', { of: [change] }, this.#lastConnection), (reply) => {
          if (reply.status === 'done') this.#acknowledged = Math.max(this.#acknowledged, reply.revision ?? 0)
          return reply
        }),
      tell: activity.tell,
      toReview: parts.toReview,
      toApprove: parts.toApprove,
      changed: activity.changed,
    })
    this.line = new LiveLine({
      door: parts.wire.door,
      life: this.life,
      ticket: checkedTicket(parts.wire.ticket, parts.recovery),
      hello: (ticket) => ({
        kind: 'hello',
        version: contractVersion,
        id: parts.id,
        revision: this.copy.revision,
        ticket,
        ...(this.#lastConnection === undefined ? {} : { connection: this.#lastConnection }),
      }),
      heard: (message) => this.#hear(message),
      moved: (state) => this.#moved(state),
      failed: (failure) => this.#failed(failure),
      waitsForAnswer: () =>
        this.#connection === undefined ||
        this.copy.waiting.length > 0 ||
        this.journal?.pending === true ||
        this.holds.unanswered,
    })
    this.holds = new Holds({
      send: (message) => {
        this.line.send(message)
      },
      online: () => this.line.isWelcome,
      taken: (place, why) => {
        this.drafts.heldBy(place, why)
      },
    })
    this.drafts = new Drafts({
      revision: () => this.copy.revision,
      hold: (place) => {
        this.holds.hold(place)
      },
      letGo: (place) => {
        this.holds.letGo(place)
      },
      send: activity.make,
      changed: activity.changed,
    })
    this.work = new ServerWork({
      calls: parts.wire.calls,
      id: parts.id,
      connection: () => this.#lastConnection,
      online: () => this.#state === 'connected',
      done: (changeId, reply) => {
        if (reply.status === 'done') this.#acknowledged = Math.max(this.#acknowledged, reply.revision ?? 0)
        if (reply.status === 'done' && reply.change !== undefined) this.steps.saved(changeId, reply.change)
        else
          parts.toApprove(reply.approvalUrl, () => {
            this.steps.lost(changeId)
            this.#activity.changed()
          })
        this.drafts.saved(changeId)
        this.#activity.changed()
      },
      failed: (changeId, says, { reason, message }) => {
        this.steps.lost(changeId)
        if (!this.drafts.refused(changeId, { reason, message, by: undefined }))
          this.#activity.tell(says === '' ? message : `${says} was not saved. ${message}`)
        this.#activity.changed()
      },
    })
  }
  get awaitingRevision() {
    return this.#acknowledged > this.copy.revision
  }
  get state() {
    return this.#state
  }
  get ended() {
    return this.#ended === 'too_large' ? 'unreadable' : this.#ended
  }
  get isTooLarge() {
    return this.#ended === 'too_large'
  }
  get title() {
    return this.#title
  }
  get role() {
    return this.#role
  }
  get isSigned() {
    return this.#isSigned
  }
  get people() {
    return this.#people
  }
  get connection() {
    return this.#connection
  }
  get lastConnection() {
    return this.#lastConnection
  }
  get lost() {
    return this.#lost
  }
  get kept() {
    return this.#kept
  }
  restoreReview(lost: Lost) {
    this.#lost = [...this.#lost, lost]
  }
  dismissLost(id: string) {
    this.#lost = this.#lost.filter((lost) => String(lost.turn) !== id)
  }
  forgetKept() {
    this.#kept = []
  }
  stop(): void {
    this.holds.lineLost()
    this.catchUp.stop()
    this.work.stop()
    this.life.close()
  }
  readonly send = (waiting: LocalCopy<Reader, Writer>['waiting'][number]): void => {
    this.line.send(changeMessage(waiting))
  }
  #hear(message: FromServer): void {
    switch (message.kind) {
      case 'welcome':
        this.#welcome(message)
        break
      case 'changed':
        this.#take(message.change)
        break
      case 'refused':
        this.#refused(message)
        break
      case 'held':
        this.holds.granted(message.turn)
        break
      case 'holding':
        this.holds.holding(message.place, message.by?.connection === this.#connection ? undefined : message.by)
        break
      case 'people':
        this.#people = message.people
        break
      case 'closed':
        this.#closed(message.tooLarge === true ? 'too_large' : message.why)
        break
      case 'now':
        if (message.revision !== undefined && message.revision > this.copy.revision && !this.catchUp.running)
          this.line.dial()
        return
      case 'watching':
      case 'files':
        return
    }
    this.#activity.changed()
  }
  #welcome(message: Extract<FromServer, { readonly kind: 'welcome' }>): void {
    if (this.#role !== message.role && atLeast(this.#role, message.role)) {
      this.#parts.mayLess(this.allKept())
      return
    }
    this.#connection = message.connection
    this.#lastConnection = message.connection
    this.#isHidden = false
    this.#doubt = undefined
    this.#title = message.title
    this.#parts.titled(message.title)
    const isSameRole = this.#role === message.role
    this.#role = message.role
    this.#people = message.people
    this.#wire.calls.heardGeneration(message.generation)
    const behind =
      message.reload || !isSameRole || (message.missed === undefined && message.revision !== this.copy.revision)
    if (behind) this.catchUp.begin(this.copy.waiting.map((w) => w.turn))
    else for (const change of message.missed ?? []) this.#take(change)
    if (!this.line.isWelcome) this.#greeted(message.nowEvery)
    this.catchUp.look()
    this.work.look()
  }
  #greeted(nowEvery: number | undefined): void {
    this.#state = 'connected'
    this.line.welcomed(nowEvery)
    for (const waiting of this.copy.waiting) this.send(waiting)
    this.holds.lineBack()
    this.#activity.greeted()
  }
  #take(change: Change): void {
    this.journal?.committed(change.changeId)
    this.steps.saved(change.changeId, change.id)
    this.#takeIn(change)
    this.drafts.saved(change.changeId)
    this.work.saved(change.changeId, change.revision)
  }
  #takeIn(change: Change): void {
    if (this.catchUp.running) {
      this.catchUp.heard(change, this.copy.waiting.find((w) => w.changeId === change.changeId)?.turn)
      return
    }
    if (change.revision > this.copy.revision + 1) {
      this.line.dial()
      return
    }
    if (change.revision > this.copy.revision) {
      this.#isSigned = false
      this.#add(this.copy.take(change))
      if (change.session !== this.#lastConnection) this.#parts.othersChanged()
    } else if (this.copy.waiting.some((w) => w.changeId === change.changeId)) this.#drop(change.changeId)
  }
  #drop(changeId: string): void {
    const mine = this.copy.waiting.find((w) => w.changeId === changeId)
    if (mine !== undefined) this.#add(this.copy.refused(mine.turn, { refused: 'deleted', message: '' }).slice(1))
  }
  #refused(message: Extract<FromServer, { readonly kind: 'refused' }>): void {
    if (message.turn === 0 && this.journal !== undefined) {
      this.journal.refused(this, message)
      return
    }
    const person = this.#people.find((p) => p.id === message.by || p.connection === message.by || p.name === message.by)
    if (this.holds.refused(message.turn, { reason: message.refused, message: message.message, by: person })) return
    this.#add(this.copy.refused(message.turn, { refused: message.refused, message: message.message }), person)
    this.catchUp.answered(message.turn)
    if (message.refused === 'not_allowed') this.#parts.stopped()
  }
  #reload(snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]): void {
    this.#isSigned = snapshot.signed
    this.#add(this.copy.reload(snapshot.bytes, snapshot.revision, saved))
    for (const change of later) this.#take(change)
    this.#activity.changed()
  }
  get isOpen(): boolean {
    return this.#ended === undefined && !this.#isHidden
  }
  get may(): Role {
    return this.#isSigned || this.#parts.onlyReads() ? 'viewer' : this.#role
  }
  #closed(why: Extract<FromServer, { readonly kind: 'closed' }>['why'] | 'too_large'): void {
    if (why === 'maintenance' || why === 'moved') {
      this.holds.lineLost()
      this.line.closedBy(why)
    } else if (why === 'restored') {
      this.#acknowledged = 0
      this.line.dial()
    } else if (why === 'deleted' || why === 'too_large') this.#end(why)
    else {
      const doubt = (this.#doubt = {}),
        still = (then: () => void): void => {
          if (this.#doubt === doubt) {
            then()
            this.#activity.changed()
          }
        }
      const hides = Effect.sync(() => still(this.#hide))
      begin(Effect.delay(hides, longestDoubt), this.life)
      begin(
        Effect.match(settled(this.#wire.ticket), {
          onSuccess: () => {
            still(() => {
              this.#hide()
              this.#end(why)
            })
          },
          onFailure: (failure) => {
            still(() => {
              this.#failed(failure)
            })
          },
        }),
      )
    }
  }
  readonly #hide = (): void => {
    if (!this.isOpen) return
    this.drafts.finish()
    this.#kept = [...this.#kept, ...this.drafts.giveBack()]
    this.#isHidden = true
    this.#parts.endedFor()
  }
  #end(why: Exclude<Ended, 'checking'> | 'too_large'): void {
    if (this.#ended !== undefined) return
    this.#kept = this.allKept()
    this.#ended = why
    this.stop()
    if (why !== 'unreadable' && why !== 'too_large' && !this.#isHidden) this.#parts.endedFor()
  }
  #failed(failure: Failure): void {
    if (isPassing(failure)) {
      this.#moved('offline')
      this.line.dial()
      return
    }
    if (failure.reason === 'signed_out') {
      this.#moved('offline')
      return
    }
    this.#end(endedBy(failure))
    this.#activity.changed()
  }
  #moved(state: LineState): void {
    this.#state = state
    if (state !== 'connected') {
      this.#connection = undefined
      this.#people = []
      this.holds.lineLost()
      this.catchUp.stop()
    }
    this.#activity.changed()
  }
  #add(lost: readonly Lost[], by?: PersonHere): void {
    for (const one of lost) {
      this.steps.lost(one.changeId)
      this.work.lost(one.changeId)
      if (!this.drafts.refused(one.changeId, { reason: one.reason, message: one.message, by }))
        this.#lost = [...this.#lost, one]
    }
  }
  allKept(): readonly Kept[] {
    return unsavedWork(this.#kept, this.drafts, this.#lost, [...this.copy.waiting, ...this.work.waiting])
  }
}
