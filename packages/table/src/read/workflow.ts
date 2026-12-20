import { deliveries } from './delivery.ts'
import { ArtifactId, atLeast, isRefusal, PersonId, record, refuse, roles, type Change } from '@office/core'
import { z } from 'zod'
import { readWorkflow, receipt, saveWorkflow, type Run, type State } from '../file/workflow.ts'
import { fieldId } from '../model/contact.ts'
import { recordId, tableId } from '../model/records.ts'
import { definition, denied, event, invalid, parameters, preview, reference, transition, type Plan, type Workflow } from '../model/workflow.ts'

const access = record({
  artifact: ArtifactId, subject: PersonId, role: z.enum(roles), table: tableId,
  fields: z.array(fieldId).readonly(), records: z.array(recordId).readonly(),
  sources: z.array(reference).readonly(), actions: z.array(reference).readonly(),
})
export interface WorkflowAccess extends Omit<z.input<typeof access>, 'role'> { readonly role: string }
type Grant = () => WorkflowAccess | undefined
interface Job { readonly run: Run; readonly plan: Plan }
const conflict = () => refuse('changed_since', 'Reconcile the event ID and current effect before retrying')

function resume({ graph, table, subject, runs }: State, grant: Grant) {
  const jobs = new Map<string, Job>()
  const trigger = graph.trigger
  const key = (id: string, index: number) => [graph.artifact, table, subject, graph.id, id, String(index)].join('/')
  function allowed() {
    const current = access.safeParse(grant())
    if (!current.success) return denied()
    const scope = current.data
    if (scope.artifact !== graph.artifact || scope.table !== table || scope.subject !== subject || !atLeast(scope.role, 'editor')) return denied()
    if (trigger.kind === 'webhook' ? !scope.sources.includes(trigger.source) :
      scope.table !== trigger.table || !scope.fields.includes(trigger.field)) return denied()
    if (graph.nodes.some(node => node.kind !== 'branch' && !scope.actions.includes(node.action))) return denied()
    const records = new Set(scope.records)
    for (const job of jobs.values()) if (job.run.input.records.some(id => !records.has(id))) return denied()
    return records
  }
  function plan(input: z.input<typeof parameters>) {
    const visible = allowed()
    if (isRefusal(visible)) return visible
    const parsed = parameters.safeParse(input)
    if (!parsed.success) return invalid()
    if (parsed.data.records.some(id => !visible.has(id))) return denied()
    return preview(graph, parsed.data)
  }

  const initial = allowed()
  if (isRefusal(initial)) return initial
  for (const run of runs) {
    if (jobs.has(run.id) || (trigger.kind === 'change' && (run.input.flag !== true || run.input.records.length === 0))) return invalid()
    if (run.input.records.some(id => !initial.has(id))) return denied()
    const result = preview(graph, run.input)
    if (isRefusal(result) || run.receipts.length > result.effects.length ||
      run.receipts.some((item, index) => item.key !== key(run.id, index))) return invalid()
    jobs.set(run.id, { run, plan: result })
  }
  function enqueue(id: string, input: z.input<typeof parameters>) {
    const parsed = parameters.safeParse(input)
    if (!parsed.success) return invalid()
    const work = plan(parsed.data)
    if (isRefusal(work)) return work
    const prior = jobs.get(id)
    if (prior !== undefined) {
      if (JSON.stringify(prior.run.input) !== JSON.stringify(parsed.data)) return conflict()
    } else {
      if (jobs.size >= 256) return refuse('too_large', 'Archive completed workflow runs before accepting another event')
      jobs.set(id, { run: { id, input: parsed.data, receipts: [] }, plan: work })
    }
    return { id, count: work.effects.length }
  }
  function next(id: string) {
    if (isRefusal(allowed())) return denied()
    const job = jobs.get(id)
    if (job === undefined) return refuse('deleted', 'Choose a retained workflow event')
    const index = job.run.receipts.length
    const effect = job.plan.effects[index]
    return effect === undefined ? null : { ...effect, records: [...effect.records], key: key(id, index) }
  }
  function ack(id: string, effect: string, result: string) {
    const pending = next(id)
    if (isRefusal(pending)) return pending
    const job = jobs.get(id)
    if (job === undefined) return conflict()
    const prior = job.run.receipts.find(item => item.key === effect)
    if (prior !== undefined) return prior.result === result ? true : conflict()
    if (pending?.key !== effect) return conflict()
    const parsed = receipt.safeParse({ key: effect, result })
    if (!parsed.success) return invalid()
    const run = { ...job.run, receipts: [...job.run.receipts, parsed.data] }
    jobs.set(id, { run, plan: job.plan })
    return true
  }
  return Object.freeze({
    definition: () => isRefusal(allowed()) ? denied() : graph,
    preview: plan, next,
    save: () => isRefusal(allowed()) ? denied() : saveWorkflow({ graph, table, subject, runs: Array.from(jobs.values(), job => job.run) }),
    receive: (input: z.input<typeof event>) => {
      if (trigger.kind !== 'webhook' || isRefusal(allowed())) return denied()
      const parsed = event.safeParse(input)
      if (!parsed.success) return invalid()
      return parsed.data.source !== trigger.source ? denied() : enqueue(parsed.data.id, parsed.data.input)
    },
    commit: (change: Change) => {
      if (isRefusal(allowed())) return denied()
      const match = transition(graph, change)
      return match === null || isRefusal(match) ? match : enqueue(match.id, match.input)
    },
    ack, delivery: deliveries({ artifact: graph.artifact, table, subject }, next, ack),
  })
}

export function workflow(input: Workflow, grant: Grant) {
  const parsed = definition.safeParse(input)
  if (!parsed.success) return invalid()
  const current = access.safeParse(grant())
  return current.success ? resume({ graph: parsed.data, table: current.data.table, subject: current.data.subject, runs: [] }, grant) : denied()
}
export function openWorkflow(bytes: Uint8Array, grant: Grant) {
  const parsed = readWorkflow(bytes)
  return isRefusal(parsed) ? parsed : resume(parsed, grant)
}
