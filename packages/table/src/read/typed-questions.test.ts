import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function sample() {
  let id = 0
  const session = tables.create('Conditional', { context: () => ({
    ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined,
  }) })
  value(session.edit([
    { edit: 'createTable', label: 'Contact', fields: [
      { id: 'f_1', label: 'Reply', kind: 'flag', required: true },
      { id: 'f_2', label: 'Address', kind: 'email', required: false },
    ] },
    { edit: 'createForm', table: 't_1', label: 'Request', questions: [
      { field: 'f_1', required: true }, { field: 'f_2', required: true, when: { field: 'f_1', equals: 'true' } },
    ] },
  ]))
  return session
}

test('A09 rejects an unreachable typed flag condition when editing questions [cap:RT-28-EXT] [cap:RT-29-EXT]', () => {
  const session = sample()
  const before = session.save()
  expect(session.edit([{ edit: 'reviseForm', form: 'm_2', version: 1, label: 'Request', questions: [
    { field: 'f_1', required: true }, { field: 'f_2', required: true, when: { field: 'f_1', equals: 'sometimes' } },
  ] }])).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(before)
  expect(session.revision).toBe(1)
})

test('A08 checks supplied guest values during preview while accepting omitted answers [cap:RT-29-EXT] [cap:RT-30] [cap:RT-30-EXT]', () => {
  const session = sample()
  const intake = value(tables.publish(session, {
    form: 'm_2', tenant: 'one', publication: 'request', expires: 500, audience: 'guest',
  }, () => ({ tenant: 'one', publication: 'request', subject: 'u_2', now: 100, audience: 'guest', permitted: ['guest'] })))
  const yes = { field: 'f_1', display: 'true' }
  expect(value(intake.preview([])).questions).toHaveLength(1)
  expect(value(intake.preview([yes])).questions).toHaveLength(2)
  expect(intake.preview([{ ...yes, display: 'sometimes' }])).toMatchObject({ refused: 'invalid' })
  expect(intake.preview([yes, { field: 'f_2', display: 'invalid' }])).toMatchObject({ refused: 'invalid' })
  expect(session.revision).toBe(1)
})
