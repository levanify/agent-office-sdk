import { frozen, isRefusal, PersonId, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { denied, reference } from '../model/workflow.ts'

const route = z.discriminatedUnion('kind', [
  record({ kind: z.literal('http'), connection: reference, operation: reference }),
  record({ kind: z.literal('connector'), connector: reference, template: reference,
    recipients: z.array(PersonId).min(1).max(100).readonly().refine(ids => new Set(ids).size === ids.length) }),
])
const status = z.discriminatedUnion('status', [
  record({ status: z.literal('timeout') }),
  record({ status: z.literal('accepted'), key: z.string(), by: PersonId, receipt: reference }),
])
interface Scope { readonly artifact: string; readonly table: string; readonly subject: string }
interface Pending { readonly key: string; readonly node: string; readonly records: readonly string[]; readonly action: string }
interface Proposed extends Scope, Pending {}
export interface DeliveryPreview extends Proposed { readonly route: z.input<typeof route> }
export interface DeliveryHost {
  readonly resolve: (effect: Proposed) => z.input<typeof route> | undefined
  readonly approved: (effect: DeliveryPreview) => boolean
  readonly lookup: (effect: DeliveryPreview) => unknown
  readonly dispatch: (effect: DeliveryPreview) => unknown
}
const changed = () => refuse('changed_since', 'Reconcile this effect and its approved destination before retrying')
type Next = (event: string) => Pending | Refusal | null
type Ack = (event: string, key: string, receipt: string) => boolean | Refusal
export function deliveries(scope: Scope, next: Next, ack: Ack) {
  const attempted = new Map<string, string>(), active = new Set<string>()
  return (host: DeliveryHost) => {
    const prepared = new WeakMap<DeliveryPreview, string>()
    function prepare(event: string): DeliveryPreview | Refusal {
      const pending = next(event)
      if (isRefusal(pending)) return pending
      if (pending === null) return changed()
      const request = frozen({ ...scope, ...pending })
      const target = route.safeParse(host.resolve(request))
      if (!target.success) return denied()
      const preview = frozen({ ...request, route: target.data })
      const prior = attempted.get(pending.key)
      if (prior !== undefined && prior !== JSON.stringify(preview)) return changed()
      prepared.set(preview, event)
      return preview
    }
    function current(event: string, expected: string) {
      const proposal = prepare(event)
      if (isRefusal(proposal)) return proposal
      return JSON.stringify(proposal) === expected ? undefined : changed()
    }
    function send(preview: DeliveryPreview) {
      const event = prepared.get(preview)
      if (event === undefined) return denied()
      if (active.has(preview.key)) return changed()
      active.add(preview.key)
      try {
        const expected = JSON.stringify(preview)
        const stale = current(event, expected)
        if (stale !== undefined) return stale
        if (host.approved(preview) !== true) return denied()
        const previous = host.lookup(preview)
        const revoked = current(event, expected)
        if (revoked !== undefined) return revoked
        attempted.set(preview.key, expected)
        const result = status.safeParse(previous === undefined ? host.dispatch(preview) : previous)
        if (!result.success || (result.data.status === 'accepted' && (result.data.key !== preview.key || result.data.by !== preview.subject))) {
          return refuse('invalid', 'Require a matching destination receipt and authorized actor')
        }
        if (result.data.status === 'timeout') return refuse('timeout', 'Reconcile the pending delivery by key')
        const receipt = ack(event, preview.key, result.data.receipt)
        if (isRefusal(receipt)) return receipt
        attempted.delete(preview.key)
        return result.data
      } finally {
        active.delete(preview.key)
      }
    }
    return Object.freeze({ prepare, send })
  }
}
