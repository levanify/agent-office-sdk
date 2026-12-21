import { Change, isRefusal, OpenArtifact, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { records, tables, type Workflow } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const graph = {
  version: 1, artifact: 'a_1', id: 'review', entry: 'choose', trigger: { kind: 'webhook', source: 'ticket' },
  nodes: [
    { kind: 'step', id: 'manual', action: 'inspect', next: null },
    { kind: 'branch', id: 'choose', yes: 'items', no: 'stop', unknown: 'manual' },
    { kind: 'each', id: 'items', action: 'update', limit: 3, next: 'done' },
    { kind: 'step', id: 'done', action: 'finish', next: null },
    { kind: 'step', id: 'stop', action: 'decline', next: null },
  ],
} satisfies Workflow
function grant() {
  return { artifact: 'a_1', subject: 'u_1', role: 'editor', sources: ['ticket'], table: 't_1', fields: ['f_1'], records: ['r_2', 'r_3', 'r_4', 'r_5'], actions: ['inspect', 'update', 'finish', 'decline'] }
}
const input = { flag: true, records: ['r_2', 'r_3', 'r_4'] }
const event = { id: 'delivery1', source: 'ticket', input }
function sample() {
  expect(tables.workflow).toBeTypeOf('function')
  return value(tables.workflow(graph, grant))
}

test('A02 saves a connected workflow and reopens the same order, bindings and output preview [cap:RT-55]', () => {
  const run = sample()
  const before = value(run.save())
  const preview = value(run.preview(input))
  expect(preview.path).toEqual(['choose', 'items', 'done'])
  expect(preview.effects).toMatchObject([{ action: 'update', records: ['r_2'] }, { action: 'update', records: ['r_3'] }, { action: 'update', records: ['r_4'] }, { action: 'finish', records: input.records }])
  expect(run.save()).toEqual(before)
  const copy = value(tables.openWorkflow(before, grant))
  expect(copy.definition()).toEqual(graph)
  expect(copy.preview(input)).toEqual(preview)
  expect(copy.save()).toEqual(before)
})

test('A09 checks every branch and refuses disconnected, repeated, cyclic or missing nodes [cap:RT-55] [cap:RT-59]', () => {
  sample()
  const step = { kind: 'step', id: 'extra', action: 'inspect', next: null } satisfies Workflow['nodes'][number]
  for (const nodes of [[...graph.nodes, step], [...graph.nodes, { ...step, id: 'done' }], graph.nodes.slice(1), graph.nodes.map(n => n.id === 'manual' ? { ...step, id: 'manual', next: 'choose' } : n)]) {
    expect(tables.workflow({ ...graph, nodes }, grant)).toMatchObject({ refused: 'invalid' })
  }
})

test('A03 selects only one true, false or unknown path and keeps null distinct from false [cap:RT-59]', () => {
  const run = sample()
  expect(value(run.preview(input)).path).toEqual(['choose', 'items', 'done'])
  expect(run.preview({ ...input, flag: false })).toMatchObject({ path: ['choose', 'stop'], effects: [{ action: 'decline' }] })
  expect(run.preview({ ...input, flag: null })).toMatchObject({ path: ['choose', 'manual'], effects: [{ action: 'inspect' }] })
  expect(run.preview({ ...input, records: ['r_2', 'r_2'] })).toMatchObject({ refused: 'invalid' })
  expect(run.preview({ ...input, records: [...input.records, 'r_5'] })).toMatchObject({ refused: 'invalid' })
})

test('A07 accepts one provider event and refuses conflicting redelivery after reopen [cap:RT-58] [cap:RT-55]', () => {
  const run = sample()
  const first = value(run.receive(event))
  const bytes = value(run.save())
  const copy = value(tables.openWorkflow(bytes, grant))
  expect(copy.receive(event)).toEqual(first)
  expect(copy.receive({ ...event, input: { ...input, flag: false } })).toMatchObject({ refused: 'changed_since' })
  expect(copy.receive({ ...event, source: 'other' })).toMatchObject({ refused: 'not_allowed' })
  expect(copy.save()).toEqual(bytes)
})

test('A07 resumes at the failed record and reconciles identical receipts without skipping work [cap:RT-60] [cap:RT-58]', () => {
  const run = sample()
  value(run.receive(event))
  const first = value(run.next(event.id))
  if (first === null) throw new Error('Missing first task')
  expect(first).toMatchObject({ records: ['r_2'] })
  value(run.ack(event.id, first.key, 'ok1'))
  const interrupted = value(run.next(event.id))
  const copy = value(tables.openWorkflow(value(run.save()), grant))
  expect(copy.next(event.id)).toEqual(interrupted)
  expect(copy.ack(event.id, first.key, 'ok1')).toBe(true)
  expect(copy.ack(event.id, first.key, 'changed')).toMatchObject({ refused: 'changed_since' })
  expect(copy.ack(event.id, 'skip', 'ok3')).toMatchObject({ refused: 'changed_since' })
  const sent = []
  for (let i = 0; i < 3; i++) {
    const effect = value(copy.next(event.id))
    if (effect === null) throw new Error('Missing item')
    sent.push(effect.records)
    value(copy.ack(event.id, effect.key, 'accepted' + String(i)))
  }
  expect(sent).toEqual([['r_3'], ['r_4'], input.records])
  expect(copy.next(event.id)).toBeNull()
  expect(value(tables.openWorkflow(value(copy.save()), grant)).next(event.id)).toBeNull()
})

test('E03 emits only for the net committed transition into a watched value [cap:RT-56]', () => {
  sample()
  const run = value(tables.workflow({ ...graph, trigger: { kind: 'change', table: 't_1', field: 'f_1', equals: 'Ready' } }, grant))
  const file = new OpenArtifact(records, records.empty('Tasks'))
  let next = 0
  const context = { ids: { next: () => String(++next) }, author: 'u_1', now: '2026-05-01T00:00:00Z', linked: () => undefined, upload: () => undefined }
  expect(file.request([{ edit: 'createTable', label: 'Tasks', fields: [{ id: 'f_1', kind: 'text', label: 'Stage', required: true }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Draft' }] }], context, undefined)).toHaveProperty('edits')
  function change(revision: number, labels: readonly string[]) {
    const result = file.request(labels.map(display => ({ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_1', display })), context, undefined)
    if ('refusal' in result) return result.refusal
    return Change.parse({ id: 'h_' + String(revision), changeId: 'g1-' + String(revision), requestId: 'q_1', revision, by: 'u_1', byName: 'Actor', via: 'web',
      session: 'test', at: context.now, says: 'Stage', undoes: [], recorded: result })
  }
  expect(run.commit(value(change(2, ['Ready', 'Draft'])))).toBeNull()
  const accepted = value(change(3, ['Ready']))
  expect(run.commit(accepted)).toMatchObject({ id: 'h_3', count: 2 })
  const copy = value(tables.openWorkflow(value(run.save()), grant))
  expect(copy.commit(accepted)).toEqual(run.commit(accepted))
  expect(copy.next('h_3')).toMatchObject({ action: 'update', records: ['r_2'] })
  expect(copy.commit(value(change(4, ['Ready'])))).toBeNull()
  expect(copy.receive(event)).toMatchObject({ refused: 'not_allowed' })
})

test('A06 rechecks subject, records, source and action scope on checkpoint access [cap:RT-55] [cap:RT-56] [cap:RT-58] [cap:RT-60]', () => {
  sample()
  let access = grant()
  const run = value(tables.workflow(graph, () => access))
  value(run.receive(event))
  const saved = value(run.save())
  for (access of [{ ...grant(), subject: 'u_2' }, { ...grant(), records: ['r_2'] }, { ...grant(), sources: [] }, { ...grant(), actions: [] }]) {
    expect(run.save()).toMatchObject({ refused: 'not_allowed' })
    expect(run.next(event.id)).toMatchObject({ refused: 'not_allowed' })
    expect(tables.openWorkflow(saved, () => access)).toMatchObject({ refused: 'not_allowed' })
  }
  const denied = value(tables.workflow({ ...graph, trigger: { kind: 'change', table: 't_1', field: 'f_1', equals: 'Ready' } }, grant))
  expect(tables.openWorkflow(value(denied.save()), () => ({ ...grant(), fields: [] }))).toMatchObject({ refused: 'not_allowed' })
})

test('F03 refuses corrupt private workflow bytes and out-of-order receipts [cap:RT-55] [cap:RT-60]', () => {
  const run = sample()
  value(run.receive(event))
  const next = value(run.next(event.id))
  if (next === null) throw new Error('Missing first effect')
  value(run.ack(event.id, next.key, 'ok1'))
  const saved = value(run.save())
  const text = textOfBytes(saved)
  for (const bytes of [new Uint8Array([255]), saved.slice(0, -2), bytesOfText(text.replace(next.key, 'skip'))]) {
    expect(tables.openWorkflow(bytes, grant)).toMatchObject({ refused: 'invalid' })
  }
})
