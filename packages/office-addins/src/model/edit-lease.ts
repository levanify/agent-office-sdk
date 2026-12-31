import { Effect, Fiber } from 'effect'
import { answered, orRefused, type Asked } from './host-call.ts'
import type { ApprovalLog } from './activity.ts'
import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { access, type HostProvider } from './read-lease.ts'

export interface EditLease<T> {
  readonly discover: () => readonly string[]
  readonly invoke: (operation: string, request: string) => Promise<T | Refusal>
  readonly revoke: () => void
  readonly status: () => 'approved' | 'running' | 'finished' | 'closed'
}
interface Action {
  readonly operation: string
  readonly request: string
  readonly selection?: string
}

export function editLease<T>(
  log: ApprovalLog,
  provider: HostProvider,
  action: Action,
  instance: string | undefined,
  run: (live: () => boolean) => Asked<T | Refusal>,
): EditLease<T> | Refusal {
  const permit = access(log, provider, true)
  if (isRefusal(permit)) return permit
  if (instance !== undefined && instance !== permit.instance)
    return refuse('not_allowed', 'This approval belongs to another document.')
  if (action.selection !== undefined && action.selection !== permit.selection)
    return refuse('not_allowed', 'Select the approved object in the host.')
  const { live, revoke } = permit
  let pending: Fiber.Fiber<T | Refusal> | undefined
  let finished = false
  const invoke = (operation: string, request: string) =>
    Effect.gen(function* () {
      const unavailable = refuse('host_unavailable', 'Approve the operation in the connected host.')
      if (!live()) return unavailable
      if (operation !== action.operation || request !== action.request)
        return refuse('not_allowed', 'Only the approved request may run.')
      pending ??= Effect.runFork(
        orRefused(Effect.map(run(live), frozen), () => refuse('locked', 'Inspect the host before retrying.')),
      )
      const result = yield* Fiber.join(pending)
      if (!live()) return unavailable
      if (!finished) log.record(action.operation, isRefusal(result) ? 'refused' : 'edited')
      finished = true
      return live() ? result : unavailable
    })
  log.record(action.operation, 'approved')
  return {
    discover: () => (live() ? [action.operation] : []),
    status: () => (!live() ? 'closed' : finished ? 'finished' : pending ? 'running' : 'approved'),
    revoke,
    invoke: (operation, request) => answered(invoke(operation, request)),
  }
}
