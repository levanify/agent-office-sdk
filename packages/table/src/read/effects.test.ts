import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type DeliveryHost, type DeliveryPreview, type Workflow } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function example() {
  let next = 0
  const session = tables.create('Tasks', { context: () => ({ ids: { next: () => String(++next) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) })
  value(session.edit([{ edit: 'createTable', label: 'Tasks', fields: [{ id: 'f_1', label: 'Title', kind: 'text', required: true }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'draft' }] }]))
  const scope = { table: 't_1', rows: ['r_2'], read: ['f_1'], write: ['f_1'] }
  const view = tables.authorize(session, () => ({ role: 'editor', tables: [scope] }))
  expect(view.transform).toBeTypeOf('function')
  const review = { artifact: 'a_1', subject: 'u_1', table: 't_1', field: 'f_1', module: 'uppercase', version: 1, milliseconds: 50 }
  const worker = view.transform(() => review)
  return { session, scope, review, worker }
}

test('A01 applies a bounded reviewed transformation once and restores the field on undo [cap:RT-61]', () => {
  const { worker, session } = example()
  const before = session.save()
  const job = value(worker.prepare('r_2'))
  expect(job).toEqual({ module: 'uppercase', version: 1, milliseconds: 50, input: 'draft' })
  const output = { status: 'ok', elapsed: 12, value: 'DRAFT' }
  expect(worker.complete({ ...job }, output)).toMatchObject({ refused: 'not_allowed' })
  expect(worker.complete(job, output)).toMatchObject({ revision: 2 })
  expect(worker.complete(job, output)).toMatchObject({ refused: 'not_allowed' })
  const after = session.save()
  expect(value(session.page('t_1')).rows.at(0)?.cells.at(0)?.display).toBe('DRAFT')
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(after)
})

test('A06 refuses late, untyped, revoked and superseded worker results without a partial write [cap:RT-61]', () => {
  const { worker, session, scope, review } = example()
  const before = session.save()
  const output = { status: 'ok', elapsed: 10, value: 'DRAFT' }
  expect(worker.complete(value(worker.prepare('r_2')), { status: 'timeout' })).toMatchObject({ refused: 'timeout' })
  expect(worker.complete(value(worker.prepare('r_2')), { ...output, elapsed: 51 })).toMatchObject({ refused: 'timeout' })
  expect(worker.complete(value(worker.prepare('r_2')), { ...output, value: 2 })).toMatchObject({ refused: 'invalid' })
  const old = value(worker.prepare('r_2'))
  review.version = 2
  expect(worker.complete(old, output)).toMatchObject({ refused: 'not_allowed' })
  const pending = value(worker.prepare('r_2'))
  scope.write = []
  expect(worker.complete(pending, output)).toMatchObject({ refused: 'not_allowed' })
  expect(worker.prepare('r_2')).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(before)
})

const graph = { version: 1, artifact: 'a_1', id: 'review', entry: 'go', trigger: { kind: 'webhook', source: 'tickets' },
  nodes: [{ id: 'go', kind: 'step', next: null, action: 'mark' }] } satisfies Workflow
const access = () => ({ artifact: 'a_1', subject: 'u_1', role: 'editor', table: 't_1', fields: ['f_1'], records: ['r_2'], sources: ['tickets'], actions: ['mark'] })
function scheduled() {
  const run = value(tables.workflow(graph, access))
  expect(run.delivery).toBeTypeOf('function')
  value(run.receive({ source: 'tickets', id: 'job', input: { flag: true, records: ['r_2'] } }))
  return run
}
const received = (preview: DeliveryPreview) => ({ status: 'accepted', key: preview.key, by: 'u_1', receipt: 'ok1' })
const http = { kind: 'http', connection: 'approved', operation: 'update' } satisfies NonNullable<ReturnType<DeliveryHost['resolve']>>

test('A07 reconciles a lost HTTP reply with the original destination receipt after timeout [cap:RT-62]', () => {
  const run = scheduled()
  const sent: DeliveryPreview[] = []
  let accepted: ReturnType<typeof received> | undefined
  const delivery = run.delivery({
    resolve: () => http, approved: () => true, lookup: () => accepted,
    dispatch: preview => {
      sent.push(preview)
      accepted = received(preview)
      return { status: 'timeout' }
    },
  })
  const preview = value(delivery.prepare('job'))
  expect(preview).toMatchObject({ artifact: 'a_1', table: 't_1', subject: 'u_1', action: 'mark', records: ['r_2'], route: http })
  expect(sent).toEqual([])
  expect(delivery.send(preview)).toMatchObject({ refused: 'timeout' })
  expect(run.next('job')).toMatchObject({ key: preview.key })
  expect(delivery.send(preview)).toEqual(accepted)
  expect(sent).toHaveLength(1)
  expect(value(tables.openWorkflow(value(run.save()), access)).next('job')).toBeNull()
})

test('A06 requires current recipient mapping, scoped approval and correct actor attribution [cap:RT-63]', () => {
  const run = scheduled()
  let approved = false, recipient = 'u_5'
  const sent: DeliveryPreview[] = []
  const delivery = run.delivery({
    resolve: () => ({ kind: 'connector', connector: 'team', template: 'review', recipients: [recipient] }),
    approved: preview => approved && preview.route.kind === 'connector' && preview.route.recipients.at(0) === 'u_6',
    lookup: () => undefined, dispatch: preview => { sent.push(preview); return received(preview) },
  })
  const prior = value(delivery.prepare('job'))
  recipient = 'u_6'
  expect(delivery.send(prior)).toMatchObject({ refused: 'changed_since' })
  const preview = value(delivery.prepare('job'))
  expect(delivery.send(preview)).toMatchObject({ refused: 'not_allowed' })
  approved = true
  expect(delivery.send({ ...preview })).toMatchObject({ refused: 'not_allowed' })
  expect(delivery.send(preview)).toEqual(received(preview))
  expect(delivery.send(preview)).toMatchObject({ refused: 'changed_since' })
  expect(sent).toMatchObject([{ subject: 'u_1', route: { recipients: ['u_6'] } }])
  expect(run.next('job')).toBeNull()
})

test('A09 keeps an ambiguous effect pending on wrong receipt attribution and blocks destination replacement [cap:RT-62] [cap:RT-63]', () => {
  const run = scheduled()
  let route = http, attempts = 0
  const delivery = run.delivery({
    resolve: () => route, approved: () => true, lookup: () => undefined,
    dispatch: preview => { attempts++; return { ...received(preview), by: 'u_3' } },
  })
  const preview = value(delivery.prepare('job'))
  expect(delivery.send(preview)).toMatchObject({ refused: 'invalid' })
  route = { ...http, operation: 'other' }
  expect(delivery.prepare('job')).toMatchObject({ refused: 'changed_since' })
  expect(attempts).toBe(1)
  expect(run.next('job')).toMatchObject({ key: preview.key })
})
