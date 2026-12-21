import { isRefusal, type Refusal } from '@office/core'
import { textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { tables, type Access } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
function setup() {
  expect(tables.authorize).toBeTypeOf('function')
  const session = tables.create('Private', host())
  value(session.edit([
    { edit: 'createTable', label: 'Teams', fields: [
      { id: 'f_1', label: 'Name', kind: 'text', required: true }, { id: 'f_2', label: 'Internal', kind: 'text', required: false },
    ] },
    { edit: 'createTable', label: 'Time', fields: [{ id: 'f_1', label: 'Hours', kind: 'duration', required: true }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Alpha' }, { field: 'f_2', display: 'Private' }] },
    { edit: 'addRecord', table: 't_2', values: [{ field: 'f_1', display: '1:00:00' }] },
    { edit: 'addRecord', table: 't_2', values: [{ field: 'f_1', display: '9:00:00' }] },
    { edit: 'createRelation', sourceTable: 't_1', targetTable: 't_2', label: 'Effort' },
    { edit: 'setLinks', relation: 'l_6', source: 'r_3', targets: ['r_4', 'r_5'] },
  ]))
  return session
}

const access: Access = { role: 'editor', tables: [
  { table: 't_1', rows: ['r_3'], read: ['f_1'], write: ['f_1'] },
  { table: 't_2', rows: ['r_4'], read: ['f_1'], write: [] },
] }
const patch = { table: 't_1', record: 'r_3', field: 'f_1', display: 'Beta' }

test('A06 rechecks viewer, commenter, editor and revoked access on each call [cap:RT-44]', () => {
  const session = setup()
  let grant: Access | undefined = access
  const api = tables.authorize(session, () => grant)
  for (const role of ['viewer', 'commenter'] as const) {
    grant = { ...access, role }
    expect(api.patch(1, [patch])).toMatchObject({ refused: 'not_allowed' })
    expect(value(api.query('t_1', {}))).toHaveLength(1)
  }
  grant = access
  expect(api.patch(1, [patch])).toMatchObject({ revision: 2 })
  expect(api.patch(1, [patch])).toMatchObject({ refused: 'changed_since' })
  grant = undefined
  expect(api.query('t_1', {})).toMatchObject({ refused: 'not_allowed' })
  expect(api.patch(2, [patch])).toMatchObject({ refused: 'not_allowed' })
})

test('A06 refuses mixed permission patches and keeps other tables read only [cap:RT-45]', () => {
  const session = setup()
  const api = tables.authorize(session, () => access)
  const before = session.save()
  expect(api.patch(1, [patch, { ...patch, field: 'f_2' }])).toMatchObject({ refused: 'not_allowed' })
  expect(api.patch(1, [{ ...patch, table: 't_2', record: 'r_4', display: '2:00:00' }])).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(before)
  expect(api.csv('t_1', ['f_2'])).toMatchObject({ refused: 'not_allowed' })
})

test('A06 filters linked records before aggregation, predicates and CSV after reopen [cap:RT-46]', () => {
  const session = setup()
  expect(session.related('l_6', 'r_3', 'f_1')).toMatchObject({ count: 2, seconds: 36000 })
  const other = value(tables.open(value(session.save()), host()))
  const api = tables.authorize(other, () => ({ ...access, role: 'viewer' }))
  expect(api.related('l_6', 'r_3', 'f_1')).toMatchObject({ count: 1, seconds: 3600, values: [3600] })
  expect(api.query('t_1', {})).toEqual([{ id: 'r_3', cells: [{ field: 'f_1', kind: 'text', display: 'Alpha', value: 'Alpha' }] }])
  expect(api.query('t_1', { where: { field: 'f_2', equals: 'Private' } })).toMatchObject({ refused: 'invalid' })
  expect(textOfBytes(value(api.csv('t_2', ['f_1'])))).toBe('Hours\r\n1:00:00\r\n')
  expect(api).not.toHaveProperty('reader')
  expect(api).not.toHaveProperty('save')
})
