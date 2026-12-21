import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { records, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const table = { edit: 'createTable', label: 'Requests', fields: [
  { id: 'f_1', label: 'Reply', kind: 'flag', required: true },
  { id: 'f_2', label: 'Email', kind: 'email', required: false },
  { id: 'f_3', label: 'Private', kind: 'text', required: false },
] } satisfies TableEdit
const form = { edit: 'createForm', table: 't_1', label: 'Submit', questions: [
  { field: 'f_1', required: true }, { field: 'f_2', required: true, when: { field: 'f_1', equals: 'true' } },
] } satisfies TableEdit
const yes = { field: 'f_1', display: 'true' }, no = { field: 'f_1', display: 'false' }
const email = { field: 'f_2', display: 'ALPHA@EXAMPLE.org' }
const submit = { edit: 'submitForm', form: 'm_2', version: 1, answers: [yes, email] } satisfies TableEdit
function setup() {
  expect(records.listed('submitForm')?.role).toBe('editor')
  const session = tables.create('Requests', host())
  value(session.edit([table, form]))
  return session
}

test('A01 submits a versioned form through core and undoes just its record [cap:RT-28]', () => {
  const session = setup()
  const before = session.save()
  value(session.edit([submit]))
  expect(value(session.page('t_1')).rows).toMatchObject([{ id: 'r_3', cells: [{ value: true }, { value: 'ALPHA@example.org' }, { value: null }] }])
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(value(session.page('t_1')).rows).toMatchObject([{ id: 'r_3' }])
})

test('A02 previews the same visible questions after reopen and accepts the hidden branch [cap:RT-28] [cap:RT-29]', () => {
  const session = setup()
  const other = value(tables.open(value(session.save()), host()))
  expect(other.preview('m_2', [no])).toEqual([{ field: 'f_1', required: true }])
  expect(other.preview('m_2', [yes])).toEqual([{ field: 'f_1', required: true }, { field: 'f_2', required: true }])
  value(other.edit([{ ...submit, answers: [no] }]))
  expect(value(other.page('t_1')).rows).toMatchObject([{ cells: [{ value: false }, { value: null }, { value: null }] }])
})

test('A08 refuses stale versions, hidden answers and invalid conditional intake without partial rows [cap:RT-28] [cap:RT-29]', () => {
  const session = setup()
  const before = session.save()
  expect(session.edit([{ ...submit, version: 2 }])).toMatchObject({ refused: 'changed_since' })
  for (const answers of [[yes], [no, email], [yes, yes, email], [yes, { ...email, display: 'bad' }], [no, { field: 'f_3', display: 'extra' }]]) {
    expect(session.edit([submit, { ...submit, answers }])).toMatchObject({ refused: 'invalid' })
    expect(session.save()).toEqual(before)
  }
  expect(session.edit([{ ...form, questions: [...form.questions].reverse() }])).toMatchObject({ refused: 'invalid' })
})
