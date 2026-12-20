import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type Access, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let next = 0
  return { context: () => ({ ids: { next: () => String(++next) }, author: 'u_1', linked: () => undefined, upload: () => undefined, now: '2026-01-01T00:00:00Z' }) }
}
function row(status: string, order: string, time: string): TableEdit {
  return { edit: 'addRecord', table: 't_1', values: [
    { field: 'f_1', display: status }, { field: 'f_2', display: order }, { field: 'f_3', display: time }, { field: 'f_4', display: 'private' },
  ] }
}
const config = { group: 'f_1', order: 'f_2', fields: ['f_3', 'f_1'], measure: 'f_3' }
const grant = { table: 't_1', read: ['f_1', 'f_2', 'f_3', 'f_4'], write: ['f_1', 'f_2', 'f_3'], rows: ['r_2', 'r_3', 'r_4'] }
function sample() {
  const session = tables.create('Sprint', host())
  value(session.edit([
    { edit: 'createTable', label: 'Tasks', fields: [
      { id: 'f_1', kind: 'choice', required: true, label: 'Status', multiple: false, options: [{ id: 'o_1', label: 'Open' }, { id: 'o_2', label: 'Done' }] },
      { id: 'f_2', kind: 'decimal', required: true, precision: 0, label: 'Position', unit: 'rank' },
      { id: 'f_3', kind: 'duration', required: true, label: 'Time' },
      { id: 'f_4', kind: 'text', required: true, label: 'Notes' },
    ] },
    row('o_1', '10', '00:01:00'), row('o_1', '2', '00:00:30'), row('o_2', '1', '01:00:00'), row('o_1', '3', '01:00:00'),
  ]))
  let current: Access = { role: 'editor', tables: [grant] }
  const source = tables.authorize(session, () => current)
  expect(source.cards).toBeTypeOf('function')
  return { session, source, set: (next: Access) => { current = next } }
}

test('T01 filters and orders embedded cells before reconciling visible time totals [cap:BO-21] [cap:BO-22]', () => {
  const { source } = sample()
  const filter = { field: 'f_1', equals: 'o_1' }
  const result = value(source.cards('t_1', config, filter))
  expect(result.groups).toEqual([{ key: 'o_1', ids: ['r_3', 'r_2'], count: 2, seconds: 90 }])
  expect(result.rows.at(0)?.cells).toMatchObject([{ field: 'f_3', value: 30 }, { field: 'f_1', value: 'o_1', display: 'Open' }])
  expect(JSON.stringify(result)).not.toContain('private')
  value(source.patch(1, [{ table: 't_1', record: 'r_3', field: 'f_3', display: '00:02:00' }]))
  expect(source.cards('t_1', config, filter)).toMatchObject({ revision: 2, groups: [{ seconds: 180 }] })
})

test('A01 reconciles status and summary after one child move and undo [cap:BO-18] [cap:BO-22]', () => {
  const { source, session } = sample()
  const view = () => value(source.cards('t_1', config)).groups
  const before = view()
  value(source.kanban('t_1', 'f_1', 'f_2').move(1, 'r_3', 'o_2', 0))
  const after = view()
  expect(after).toContainEqual({ key: 'o_2', ids: ['r_3', 'r_4'], seconds: 3630, count: 2 })
  value(session.undo())
  expect(view()).toEqual(before)
  value(session.redo())
  expect(view()).toEqual(after)
})

test('A06 rejects hidden filters, an incompatible measure and lost column access [cap:BO-21] [cap:BO-28]', () => {
  const { source, set } = sample()
  expect(source.cards('t_1', config, { field: 'f_4', equals: 'private' })).toMatchObject({ refused: 'not_allowed' })
  expect(source.cards('t_1', { ...config, measure: 'f_1' })).toMatchObject({ refused: 'invalid' })
  set({ role: 'viewer', tables: [{ ...grant, read: ['f_1', 'f_2'], write: [] }] })
  expect(source.cards('t_1', config)).toMatchObject({ refused: 'not_allowed' })
})
