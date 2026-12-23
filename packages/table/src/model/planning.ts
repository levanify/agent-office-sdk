import {
  isRefusal,
  lastingId,
  lastingNumber,
  lastingText,
  placeFrom,
  record,
  refuse,
  type NonEmpty,
  type Touch,
} from '@office/core'
import { z } from 'zod'
import { fieldId } from './contact.ts'
import { recordId, tableId, type Base, type BaseReader, type TableReader, type Row } from './records.ts'
import { format, interval, scheduledItems, successors } from './intervals.ts'

const date = lastingText('PlannedDay', 10, /^\d{4}-\d{2}-\d{2}$/)
const entry = record({ id: recordId, start: date, end: date })
const lag = lastingNumber('LagDays').refine((n) => Number.isSafeInteger(n) && n >= 0)
const edge = record({ kind: z.literal('finishToStart'), from: recordId, to: recordId, lag })
const snapshot = record({ id: lastingId('PlanRevision', 'b_'), items: z.array(entry).min(1).readonly() })
export const planning = record({
  start: fieldId,
  end: fieldId,
  links: z.array(edge).max(1000).readonly(),
  baseline: snapshot.optional(),
})
export type Planning = z.output<typeof planning>
export const planChange = record({ table: tableId, before: planning.nullable(), after: planning.nullable() })
export type PlanChange = z.output<typeof planChange>
export const planFields = Object.freeze({ table: z.string(), start: z.string(), end: z.string() })
const missing = () => refuse('deleted', 'Choose an existing task table')
const invalid = () =>
  refuse('invalid', 'Choose distinct date fields and acyclic finish-to-start constraints among scheduled records')
const stale = () => refuse('changed_since', 'Read the current schedule before editing')
const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b)

function dated(plan: Planning, row: Row | undefined) {
  return (
    row !== undefined &&
    [plan.start, plan.end].every((field) => row.values.some((v) => v.field === field && v.display !== null))
  )
}
export function keepsLinks(table: TableReader, row: Row) {
  const plan = table.planning
  return (
    plan === undefined || !plan.links.some((edge) => edge.from === row.id || edge.to === row.id) || dated(plan, row)
  )
}
export function planned(table: TableReader, id: string) {
  const plan = table.planning
  return (
    plan !== undefined &&
    (plan.links.some((edge) => edge.from === id || edge.to === id) ||
      plan.baseline?.items.some((item) => item.id === id) === true)
  )
}
export function validPlanning(table: TableReader, plan: Planning) {
  if (
    plan.start === plan.end ||
    [plan.start, plan.end].some(
      (key) => !table.definition.fields.some((field) => field.id === key && field.kind === 'date'),
    )
  )
    return false
  if (plan.links.length === 0 && plan.baseline === undefined) return false
  const seen = new Set<string>()
  for (const item of plan.baseline?.items ?? []) {
    if (!table.rows.has(item.id) || seen.has(item.id) || interval(item.id, item.start, item.end) === undefined)
      return false
    seen.add(item.id)
  }
  const next = new Map<string, Set<string>>(),
    pending = new Map<string, number>()
  for (const link of plan.links) {
    if (!dated(plan, table.rows.get(link.from)) || !dated(plan, table.rows.get(link.to))) return false
    const children = next.get(link.from) ?? new Set<string>()
    if (children.has(link.to)) return false
    children.add(link.to)
    next.set(link.from, children)
    pending.set(link.to, (pending.get(link.to) ?? 0) + 1)
  }
  const ready = Array.from(next.keys()).filter((key) => !pending.has(key))
  for (const key of ready)
    for (const child of next.get(key) ?? []) {
      const count = (pending.get(child) ?? 0) - 1
      if (count === 0) {
        pending.delete(child)
        ready.push(child)
      } else pending.set(child, count)
    }
  return pending.size === 0
}

type Source = { readonly table: string; readonly start: string; readonly end: string }
type Link = z.input<typeof edge>
export function planEdit(
  state: BaseReader,
  input: Source,
  operation: { readonly links: readonly Link[] } | { readonly revision: string },
) {
  const key = tableId.safeParse(input.table)
  if (!key.success) return invalid()
  const table = state.tables.get(key.data)
  if (table === undefined) return missing()
  const before = table.planning ?? null
  const { start, end } = input
  if (before !== null && (before.start !== start || before.end !== end)) return invalid()
  const items = scheduledItems(table, start, end)
  const links = 'links' in operation ? operation.links : (before?.links ?? [])
  let baseline = before?.baseline
  if ('revision' in operation) {
    if (baseline !== undefined) return refuse('invalid', 'A frozen baseline cannot be overwritten')
    if (isRefusal(items)) return invalid()
    const captured = snapshot.safeParse({
      id: operation.revision,
      items: Array.from(items.values(), (item) => ({
        id: item.id,
        start: format(item.start),
        end: format(item.end),
      })).sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)),
    })
    if (!captured.success) return invalid()
    baseline = captured.data
  }
  if (
    links.length > 0 &&
    (isRefusal(items) ||
      isRefusal(
        successors(
          items,
          links.map(({ from, to, lag }) => ({ from, to, lag })),
        ),
      ))
  )
    return invalid()
  const after = links.length === 0 && baseline === undefined ? null : { start, end, links, baseline }
  const step = planChange.safeParse({ table: key.data, before, after })
  if (!step.success || same(step.data.before, step.data.after)) return invalid()
  return step.data
}
export function checkCapture(state: BaseReader, step: PlanChange) {
  const { table, after } = step
  if (after?.baseline === undefined) return invalid()
  const current = planEdit(state, { table, start: after.start, end: after.end }, { revision: after.baseline.id })
  if (isRefusal(current)) return current
  return same(step, current) ? undefined : stale()
}
export function checkDependencies(state: BaseReader, step: PlanChange) {
  const fields = step.after ?? step.before
  if (fields === null) return invalid()
  const current = planEdit(
    state,
    { table: step.table, start: fields.start, end: fields.end },
    { links: step.after?.links ?? [] },
  )
  if (isRefusal(current)) return current
  return same(step, current) ? undefined : stale()
}
export function checkPlan(state: BaseReader, step: PlanChange) {
  const table = state.tables.get(step.table)
  if (table === undefined) return missing()
  if (!same(table.planning ?? null, step.before)) return stale()
  return step.after !== null && !validPlanning(table, step.after) ? invalid() : undefined
}
export function planTouches(_state: BaseReader, step: PlanChange): NonEmpty<Touch> {
  return [{ writes: placeFrom(step.table), what: 'content' }]
}
export function applyPlan(state: Base, step: PlanChange): PlanChange {
  const table = state.tables.get(step.table)
  if (table === undefined) throw Error('Missing checked task table')
  table.plan(step.after ?? undefined)
  return { table: step.table, before: step.after, after: step.before }
}
