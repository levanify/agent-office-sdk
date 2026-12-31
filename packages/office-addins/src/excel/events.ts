import { Deferred, Effect } from 'effect'
import { answered, asked, atOnce, inHost, orRefused, synced, type Asked } from '../model/host-call.ts'
import type { ApprovalLog } from '../model/activity.ts'
import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import type { ReadLease } from '../model/read-lease.ts'
import type { Definition } from '../model/source.ts'
import { resolve } from './bindings.ts'
import type { ExcelRuntime, Request } from './excel.ts'
import type { Comparison } from './reconcile.ts'

interface Session {
  readonly until: (stop: () => void) => () => void
}
type Notice = (value: Comparison | Refusal) => void
type Outcome = Promise<Refusal | undefined>

export interface Connected extends ReadLease<Comparison> {
  readonly watch: (session: Session, notify: Notice) => Outcome
  readonly close: () => Outcome
}

const unavailable = () => refuse('host_unavailable', 'Connect and approve the binding again.')
const unsupported = () => refuse('unsupported', 'Use manual review. Binding events are unavailable.')

export function connected(
  log: ApprovalLog,
  excel: ExcelRuntime,
  saved: Definition,
  lease: ReadLease<Comparison>,
): Connected {
  let registration: Deferred.Deferred<Refusal | undefined> | undefined
  let remove: Asked<void> | undefined
  let unsubscribe: (() => void) | undefined
  let detach: (() => void) | undefined
  let closing: Deferred.Deferred<Refusal | undefined> | undefined
  const closed = () => closing !== undefined
  const release = Effect.gen(function* () {
    if (registration) yield* Deferred.await(registration)
    unsubscribe?.()
    detach?.()
    const removed = remove === undefined ? Effect.undefined : Effect.as(remove, undefined)
    const problem = yield* orRefused<undefined>(removed, () =>
      refuse('host_unavailable', 'Reopen the pane. Excel could not confirm event removal.'),
    )
    remove = undefined
    detach = undefined
    return problem
  })
  const close = () => {
    lease.revoke()
    if (closing === undefined) {
      closing = Deferred.makeUnsafe()
      Effect.runFork(Deferred.into(release, closing))
    }
    return answered(Deferred.await(closing))
  }
  const revoke = () => {
    void close()
  }
  const discover = () => {
    const names = lease.discover()
    if (names.length === 0) revoke()
    return names
  }
  const register = (invalidate: () => Promise<void>): Effect.Effect<Refusal | undefined> => {
    const resume = excel.resume
    if (typeof resume !== 'function') return Effect.succeed(unsupported())
    const subscribed = inHost(excel, (context: Request) =>
      Effect.gen(function* () {
        const events = context.runtime
        if (typeof events?.load !== 'function') return unsupported()
        events.load('enableEvents')
        const slot = yield* resolve(context, saved.binding)
        if (isRefusal(slot)) return slot
        if (slot.state !== 'bound' || JSON.stringify(slot.saved) !== JSON.stringify(saved))
          return refuse('changed_since', 'Review the Excel binding again.')
        const changed = slot.item.onDataChanged
        if (events.enableEvents !== true || typeof changed?.add !== 'function') return unsupported()
        if (lease.discover().length === 0) return unavailable()
        const handle = changed.add(invalidate)
        const removed = (request: Pick<Request, 'sync'>) =>
          Effect.suspend(() => {
            handle.remove()
            return Effect.asVoid(synced(request))
          })
        remove = asked(() => resume(handle.context, (request) => answered(removed(request))))
        yield* synced(context)
        return undefined
      }),
    )
    return orRefused(subscribed, () => refuse('host_unavailable', 'Excel could not confirm the subscription.'))
  }
  const watch = (session: Session, notify: Notice) =>
    Effect.gen(function* () {
      if (discover().length === 0) return unavailable()
      if (registration) return refuse('locked', 'This binding already has a subscription request.')
      unsubscribe = log.onRevoke(revoke)
      detach = session.until(revoke)
      if (closed()) return unavailable()
      let ready = false,
        dirty = false
      const drained = atOnce(
        Effect.gen(function* () {
          while (dirty && !closed()) {
            dirty = false
            const result = yield* asked(() => lease.invoke('excel.reconcile'))
            if (closed()) return
            if (isRefusal(result)) {
              revoke()
              notify(result)
              return
            }
            notify(frozen({ ...result, mode: 'automatic' }))
          }
        }),
      )
      const invalidated = Effect.suspend(() => {
        if (!ready || closed()) return Effect.void
        dirty = true
        return drained
      })
      registration = Deferred.makeUnsafe()
      Effect.runFork(
        Deferred.into(
          register(() => answered(invalidated)),
          registration,
        ),
      )
      const problem = yield* Deferred.await(registration)
      if (discover().length === 0) return unavailable()
      if (problem) {
        if (problem.refused !== 'unsupported') revoke()
        return problem
      }
      ready = true
      yield* invalidated
      return closed() ? unavailable() : undefined
    })
  const invoke = (operation: string) =>
    Effect.gen(function* () {
      const result = yield* asked(() => lease.invoke(operation))
      discover()
      return result
    })
  return {
    close,
    revoke,
    discover,
    activity: lease.activity,
    invoke: (operation) => answered(invoke(operation)),
    watch: (session, notify) => answered(watch(session, notify)),
  }
}
