import { ArtifactId, Change, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { displayText, fieldId } from './contact.ts'
import { patch } from './record-change.ts'
import { recordId, tableId } from './records.ts'

export const reference = z.string().regex(/^[A-Za-z0-9_-]{1,128}$/)
const trigger = z.discriminatedUnion('kind', [
  record({ kind: z.literal('webhook'), source: reference }),
  record({ kind: z.literal('change'), table: tableId, field: fieldId, equals: displayText }),
])
const action = Object.freeze({ id: reference, action: reference, next: reference.nullable() })
const node = z.discriminatedUnion('kind', [
  record({ kind: z.literal('branch'), id: reference, yes: reference, no: reference, unknown: reference }),
  record({ kind: z.literal('each'), ...action, limit: z.int().min(1).max(500) }),
  record({ kind: z.literal('step'), ...action }),
])
export const definition = record({ version: z.literal(1), artifact: ArtifactId, id: reference, entry: reference, trigger, nodes: z.array(node).min(1).max(128).readonly() }).refine(linked)
export type Graph = z.output<typeof definition>
export type Workflow = z.input<typeof definition>

function linked(definition: { readonly entry: string; readonly nodes: readonly z.output<typeof node>[] }) {
  const nodes = new Map(definition.nodes.map(item => [item.id, item]))
  if (nodes.size !== definition.nodes.length || !nodes.has(definition.entry)) return false
  const incoming = new Map<string, number>(), edges = new Map<string, readonly string[]>()
  for (const item of definition.nodes) {
    const targets = item.kind === 'branch' ? [item.yes, item.no, item.unknown] : item.next === null ? [] : [item.next]
    edges.set(item.id, targets)
    for (const id of targets) {
      if (!nodes.has(id)) return false
      incoming.set(id, (incoming.get(id) ?? 0) + 1)
    }
  }
  if (incoming.has(definition.entry)) return false
  const queue = [definition.entry]
  for (const id of queue) {
    for (const target of edges.get(id) ?? []) {
      const count = (incoming.get(target) ?? 0) - 1
      incoming.set(target, count)
      if (count === 0) queue.push(target)
    }
  }
  return queue.length === nodes.size
}

export const parameters = record({
  flag: z.boolean().nullable(),
  records: z.array(recordId).max(500).readonly().refine(ids => new Set(ids).size === ids.length),
})
export const event = record({ id: reference, source: reference, input: parameters })
export const invalid = () => refuse('invalid', 'Use a connected acyclic workflow with valid input and ordered receipts')
export const denied = () => refuse('not_allowed', 'Use an authorized workflow, trigger, operation and record scope')
interface Effect { readonly node: string; readonly action: string; readonly records: readonly string[] }
export interface Plan { readonly path: readonly string[]; readonly effects: readonly Effect[] }

export function preview(graph: Graph, input: z.output<typeof parameters>): Plan | Refusal {
  const nodes = new Map(graph.nodes.map(item => [item.id, item]))
  const path: string[] = [], effects: Effect[] = []
  let id: string | null = graph.entry
  while (id !== null) {
    const step = nodes.get(id)
    if (step === undefined) return invalid()
    path.push(step.id)
    if (step.kind === 'branch') {
      id = input.flag === null ? step.unknown : input.flag ? step.yes : step.no
      continue
    }
    if (step.kind === 'each') {
      if (input.records.length > step.limit) return invalid()
      for (const row of input.records) effects.push({ node: step.id, action: step.action, records: [row] })
    } else effects.push({ node: step.id, action: step.action, records: input.records })
    if (effects.length > 1000) return invalid()
    id = step.next
  }
  return { path, effects }
}

export function transition(graph: Graph, input: Change) {
  const watch = graph.trigger
  if (watch.kind !== 'change') return denied()
  const commit = Change.safeParse(input)
  if (!commit.success) return invalid()
  const rows = new Map<string, { readonly before: string | null; readonly after: string | null }>()
  for (const stored of commit.data.recorded.edits) {
    if (stored.edit !== 'setField') continue
    const parsed = patch.safeParse(stored.recorded)
    if (!parsed.success || stored.version !== 1) return invalid()
    const { table, field, id, before, after } = parsed.data
    if (table !== watch.table || field !== watch.field) continue
    const prior = rows.get(id)
    if (prior !== undefined && prior.after !== before) return invalid()
    rows.set(id, { before: prior === undefined ? before : prior.before, after })
  }
  const matched = Array.from(rows).flatMap(([id, pair]) => pair.before !== watch.equals && pair.after === watch.equals ? [id] : [])
  return matched.length === 0 ? null : { id: commit.data.id, input: { flag: true, records: matched } }
}
