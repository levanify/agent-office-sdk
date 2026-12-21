import { ArtifactId, isRefusal, PersonId, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { displayValue, fieldId } from '../model/contact.ts'
import { recordId, tableId } from '../model/records.ts'
import { reference } from '../model/workflow.ts'
import type { ViewHost } from './view-host.ts'

const review = record({
  artifact: ArtifactId, subject: PersonId, table: tableId, field: fieldId, module: reference,
  version: z.int().positive(), milliseconds: z.int().min(1).max(5000),
})
const output = z.discriminatedUnion('status', [
  record({ status: z.literal('ok'), elapsed: z.number().nonnegative(), value: displayValue }),
  record({ status: z.literal('timeout') }),
])
export type ModuleReview = z.input<typeof review>
export interface TransformTicket { readonly module: string; readonly version: number; readonly milliseconds: number; readonly input: string }
const denied = () => refuse('not_allowed', 'Use a current reviewed module and a writable text field')
type CanWrite = (table: string, field: string, row: string) => boolean
export function transform(host: ViewHost, canWrite: CanWrite, resolve: () => ModuleReview | undefined) {
  const tickets = new WeakMap<TransformTicket, { readonly revision: number; readonly row: string; readonly approval: string }>()
  function source(row: string) {
    const approved = review.safeParse(resolve()), key = recordId.safeParse(row)
    if (!approved.success || !key.success) return denied()
    const { table, field } = approved.data
    if (!canWrite(table, field, row)) return denied()
    const visible = host.current(table)
    if (isRefusal(visible)) return denied()
    const index = visible.definition.fields.findIndex(f => f.id === field && f.kind === 'text')
    const input = visible.rows.get(key.data)?.values[index]?.display
    if (typeof input !== 'string') return denied()
    return { approved: approved.data, input }
  }

  return Object.freeze({
    prepare: (row: string): TransformTicket | Refusal => {
      const data = source(row)
      if (isRefusal(data)) return data
      const { module, version, milliseconds } = data.approved
      const ticket = Object.freeze({ module, version, milliseconds, input: data.input })
      tickets.set(ticket, { row, revision: host.revision(), approval: JSON.stringify(data.approved) })
      return ticket
    },
    complete: (ticket: TransformTicket, result: unknown) => {
      const job = tickets.get(ticket)
      if (job === undefined) return denied()
      tickets.delete(ticket)
      const data = source(job.row)
      if (isRefusal(data) || job.approval !== JSON.stringify(data.approved)) return denied()
      if (job.revision !== host.revision() || ticket.input !== data.input) return refuse('changed_since', 'Prepare this step on the current record')
      const answer = output.safeParse(result)
      if (!answer.success) return refuse('invalid', 'Return a typed text result with measured elapsed time')
      if (answer.data.status === 'timeout' || answer.data.elapsed > ticket.milliseconds) return refuse('timeout', 'The transformation exceeded its execution budget')
      return host.patch(job.revision, [{ table: data.approved.table, field: data.approved.field, record: job.row, display: answer.data.value }])
    },
  })
}
