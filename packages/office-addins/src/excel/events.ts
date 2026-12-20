import type { ApprovalLog } from '../model/activity.ts'
import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import type { ReadLease } from '../model/read-lease.ts'
import type { Definition } from '../model/source.ts'
import { resolve } from './bindings.ts'
import type { ExcelRuntime } from './excel.ts'
import type { Comparison } from './reconcile.ts'

interface Session { readonly until: (stop: () => void) => () => void }
type Notice = (value: Comparison | Refusal) => void
type Outcome = Promise<Refusal | undefined>

export interface Connected extends ReadLease<Comparison> {
  readonly watch: (session: Session, notify: Notice) => Outcome
  readonly close: () => Outcome
}

const unavailable = () => refuse('host_unavailable', 'Connect and approve the binding again.')
const unsupported = () => refuse('unsupported', 'Use manual review. Binding events are unavailable.')

export function connected(log: ApprovalLog, excel: ExcelRuntime, saved: Definition, lease: ReadLease<Comparison>): Connected {
  let registration: Outcome | undefined
  let remove: (() => Promise<void>) | undefined
  let unsubscribe: (() => void) | undefined
  let detach: (() => void) | undefined
  let closing: Outcome | undefined
  const closed = () => closing !== undefined
  const release = async () => {
    await registration
    unsubscribe?.()
    detach?.()
    try {
      await remove?.()
      return undefined
    } catch {
      return refuse('host_unavailable', 'Reopen the pane. Excel could not confirm event removal.')
    } finally {
      remove = undefined
      detach = undefined
    }
  }
  const close = () => {
    lease.revoke()
    closing ??= release()
    return closing
  }
  const revoke = () => { void close() }
  const discover = () => {
    const names = lease.discover()
    if (names.length === 0) revoke()
    return names
  }
  const register = async (invalidate: () => Promise<void>) => {
    const resume = excel.resume
    if (typeof resume !== 'function') return unsupported()
    try {
      return await excel.run(async (context) => {
        const events = context.runtime
        if (typeof events?.load !== 'function') return unsupported()
        events.load('enableEvents')
        const slot = await resolve(context, saved.binding)
        if (isRefusal(slot)) return slot
        if (slot.state !== 'bound' || JSON.stringify(slot.saved) !== JSON.stringify(saved)) return refuse('changed_since', 'Review the Excel binding again.')
        const changed = slot.item.onDataChanged
        if (events.enableEvents !== true || typeof changed?.add !== 'function') return unsupported()
        if (lease.discover().length === 0) return unavailable()
        const handle = changed.add(invalidate)
        remove = () => resume(handle.context, async (request) => {
          handle.remove()
          await request.sync()
        })
        await context.sync()
        return undefined
      })
    } catch {
      return refuse('host_unavailable', 'Excel could not confirm the subscription.')
    }
  }
  return {
    close, revoke, discover, activity: lease.activity,
    async invoke(operation) {
      const result = await lease.invoke(operation)
      discover()
      return result
    },
    async watch(session, notify) {
      if (discover().length === 0) return unavailable()
      if (registration) return refuse('locked', 'This binding already has a subscription request.')
      unsubscribe = log.onRevoke(revoke)
      detach = session.until(revoke)
      if (closed()) return unavailable()
      let ready = false, dirty = false
      let draining: Promise<void> | undefined
      const drain = async () => {
        try {
          while (dirty && !closed()) {
            dirty = false
            const result = await lease.invoke('excel.reconcile')
            if (closed()) return
            if (isRefusal(result)) {
              revoke()
              notify(result)
              return
            }
            notify(frozen({ ...result, mode: 'automatic' }))
          }
        } finally {
          draining = undefined
        }
      }
      const invalidate = async () => {
        if (!ready || closed()) return
        dirty = true
        draining ??= drain()
        await draining
      }
      registration = register(invalidate)
      const problem = await registration
      if (discover().length === 0) return unavailable()
      if (problem) {
        if (problem.refused !== 'unsupported') revoke()
        return problem
      }
      ready = true
      await invalidate()
      return closed() ? unavailable() : undefined
    },
  }
}
