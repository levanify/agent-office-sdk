import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'

const id = z.string().trim().min(1).max(255)
const scope = z.object({
  tenant: id, principal: id, instance: id, selection: id, revision: z.int().nonnegative(),
  connected: z.literal(true), permitted: z.literal(true), now: z.int().nonnegative(),
})
export interface HostProvider {
  readonly current: () => unknown
  readonly expires: number
}
interface Activity { readonly operation: string; readonly outcome: string }
export interface ReadLease<T> {
  readonly discover: () => readonly string[]
  readonly invoke: (operation: string) => Promise<T | Refusal>
  readonly revoke: () => void
  readonly activity: () => readonly Activity[]
}

function authority(provider: HostProvider) {
  try {
    const parsed = scope.safeParse(provider.current())
    return parsed.success ? parsed.data : undefined
  } catch {
    return undefined
  }
}
const unavailable = () => refuse('host_unavailable', 'Connect and approve the selection again.')

export function readLease<T, V>(provider: HostProvider, snapshot: T, read: () => Promise<T | Refusal>, operations: ReadonlyMap<string, (source: T) => V | Refusal>): ReadLease<V> | Refusal {
  const initial = authority(provider)
  if (!initial || !Number.isSafeInteger(provider.expires) || initial.now >= provider.expires) return unavailable()
  const expires = provider.expires, history: Activity[] = []
  let active = true
  function live() {
    if (!active) return false
    const next = authority(provider)
    active = next !== undefined && next.tenant === initial?.tenant && next.principal === initial.principal
      && next.instance === initial.instance && next.selection === initial.selection && next.revision === initial.revision
      && next.now >= initial.now && next.now < expires
    return active
  }
  return {
    discover: () => live() ? [...operations.keys()] : [],
    revoke() { active = false },
    activity: () => frozen([...history]),
    async invoke(operation) {
      if (!live()) return unavailable()
      const project = operations.get(operation)
      if (!project) return refuse('not_allowed', 'This operation was not approved.')
      const result = await read().catch(unavailable)
      if (!live()) return unavailable()
      const output = isRefusal(result) ? unavailable()
        : JSON.stringify(snapshot) === JSON.stringify(result) ? project(result) : refuse('changed_since', 'Review the updated selection.')
      if (isRefusal(output)) active = false
      if (history.length === 100) history.shift()
      history.push({ operation, outcome: isRefusal(output) ? output.refused : 'read' })
      return output
    },
  }
}
