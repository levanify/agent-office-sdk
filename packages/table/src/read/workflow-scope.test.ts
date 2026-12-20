import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type Workflow } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

test('A06 refuses retained webhook effects after switching tables with the same record IDs [cap:RT-55] [cap:RT-58] [cap:RT-60]', () => {
  const spec = { version: 1, artifact: 'a_1', id: 'review', entry: 'go', trigger: { kind: 'webhook', source: 'tickets' },
    nodes: [{ id: 'go', kind: 'step', next: null, action: 'mark' }] } satisfies Workflow
  let table = 't_1'
  const grant = () => ({ artifact: 'a_1', subject: 'u_1', role: 'editor', table, fields: ['f_1'], records: ['r_2'], sources: ['tickets'], actions: ['mark'] })
  const first = value(tables.workflow(spec, grant))
  const event = { source: 'tickets', id: 'job1', input: { flag: true, records: ['r_2'] } }
  value(first.receive(event))
  const effect = value(first.next('job1'))
  if (effect === null) throw new Error('Missing effect')
  const bytes = value(first.save())
  table = 't_2'
  expect(first.next('job1')).toMatchObject({ refused: 'not_allowed' })
  expect(first.ack('job1', effect.key, 'receipt')).toMatchObject({ refused: 'not_allowed' })
  expect(tables.openWorkflow(bytes, grant)).toMatchObject({ refused: 'not_allowed' })
  const second = value(tables.workflow(spec, grant))
  value(second.receive(event))
  expect(value(second.next('job1'))?.key).not.toEqual(effect.key)
  table = 't_1'
  expect(first.save()).toEqual(bytes)
})
