import { answered, orRefused, type Asked } from './host-call.ts'
import type { ApprovalLog } from './activity.ts'
import { readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { Effect, Result, Schema } from 'effect'

const id = Schema.String.check(
  Schema.isMinLength(1),
  Schema.isMaxLength(255),
  Schema.makeFilter((text) => text.trim() === text),
)
const scope = Schema.Struct({
  tenant: id,
  principal: id,
  instance: id,
  selection: id,
  revision: Schema.Natural,
  editor: Schema.optional(Schema.Boolean),
  connected: Schema.Literal(true),
  permitted: Schema.Literal(true),
  now: Schema.Natural,
})
export interface HostProvider {
  readonly current: () => unknown
  readonly expires: number
}

export function duringReview(provider: HostProvider, approved: () => boolean): HostProvider {
  return { expires: provider.expires, current: () => (approved() ? provider.current() : undefined) }
}

interface Activity {
  readonly operation: string
  readonly outcome: string
}
export interface ReadLease<T> {
  readonly discover: () => readonly string[]
  readonly invoke: (operation: string) => Promise<T | Refusal>
  readonly revoke: () => void
  readonly activity: () => readonly Activity[]
}

function authority(provider: HostProvider) {
  try {
    const parsed = readAs(scope, provider.current())
    return Result.isSuccess(parsed) ? parsed.success : undefined
  } catch {
    return refuse('host_unavailable', 'The host could not confirm this session.')
  }
}
const unavailable = () => refuse('host_unavailable', 'Connect and approve the selection again.')

export function access(log: ApprovalLog, provider: HostProvider, editing: boolean) {
  const current = log.scope()
  const initial = authority(provider)
  if (!initial || isRefusal(initial) || !Number.isSafeInteger(provider.expires) || initial.now >= provider.expires)
    return unavailable()
  const expires = provider.expires
  let active = true
  let observed = initial.now
  if (editing && !initial.editor) return unavailable()
  const live = () => {
    if (!active || !current()) return false
    const next = authority(provider)
    if (next === undefined || isRefusal(next)) {
      active = false
      return false
    }
    active =
      (!editing || next.editor === true) &&
      next.tenant === initial.tenant &&
      next.principal === initial.principal &&
      next.instance === initial.instance &&
      next.selection === initial.selection &&
      next.revision === initial.revision &&
      next.now >= observed &&
      next.now < expires
    observed = next.now
    return active
  }
  return {
    live,
    tenant: initial.tenant,
    revision: initial.revision,
    instance: initial.instance,
    selection: initial.selection,
    revoke: () => {
      active = false
    },
  }
}

export function readLease<T, V>(
  log: ApprovalLog,
  provider: HostProvider,
  snapshot: T,
  read: () => Asked<T | Refusal>,
  operations: ReadonlyMap<string, (source: T) => V | Refusal>,
): ReadLease<V> | Refusal {
  const approved = new Map<string, (instance: string) => Asked<V | Refusal>>()
  for (const [operation, project] of operations) {
    const current = (result: T | Refusal): V | Refusal => {
      if (isRefusal(result)) return unavailable()
      return JSON.stringify(snapshot) === JSON.stringify(result)
        ? project(result)
        : refuse('changed_since', 'Review the updated selection.')
    }
    approved.set(operation, () => Effect.map(read(), current))
  }
  return approvedReads(log, provider, approved)
}

export function approvedReads<V>(
  log: ApprovalLog,
  provider: HostProvider,
  operations: ReadonlyMap<string, (instance: string) => Asked<V | Refusal>>,
  requiredInstance?: string,
): ReadLease<V> | Refusal {
  const permit = access(log, provider, false)
  if (isRefusal(permit)) return permit
  if (requiredInstance !== undefined && permit.instance !== requiredInstance)
    return refuse('not_allowed', 'Select the approved workbook.')
  const { live, revoke } = permit
  const history: Activity[] = []
  for (const name of operations.keys()) log.record(name, 'approved')
  const read = (operation: string) =>
    Effect.gen(function* () {
      if (!live()) return unavailable()
      const project = operations.get(operation)
      if (!project) return refuse('not_allowed', 'This operation was not approved.')
      const output = yield* orRefused(project(permit.instance), unavailable)
      if (!live()) return unavailable()
      log.record(operation, isRefusal(output) ? 'refused' : 'read')
      if (!live()) return unavailable()
      if (isRefusal(output)) revoke()
      if (history.length === 100) history.shift()
      history.push({ operation, outcome: isRefusal(output) ? output.refused : 'read' })
      return output
    })
  return {
    discover: () => (live() ? [...operations.keys()] : []),
    revoke,
    activity: () => frozen([...history]),
    invoke: (operation) => answered(read(operation)),
  }
}
