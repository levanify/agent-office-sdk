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
function row(group: string | null, order: string): TableEdit {
  return { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: group }, { field: 'f_2', display: order }] }
}
const grant = { table: 't_1', rows: ['r_2', 'r_3', 'r_4'], read: ['f_1', 'f_2'], write: ['f_1', 'f_2'] }
const access: Access = { role: 'editor', tables: [grant] }
function setup() {
  const session = tables.create('Tasks', host())
  value(session.edit([
    { edit: 'createTable', label: 'Tasks', fields: [
      { id: 'f_1', kind: 'choice', label: 'Status', required: false, multiple: false, options: [{ id: 'o_1', label: 'New' }, { id: 'o_2', label: 'Ready' }] },
      { id: 'f_2', kind: 'decimal', label: 'Rank', required: true, precision: 0, unit: 'position' },
    ] },
    row('o_1', '1'), row('o_2', '10'), row('o_2', '2'), row(null, '1'),
  ]))
  let current: Access | undefined = access
  const api = tables.authorize(session, () => current)
  expect(api.kanban).toBeTypeOf('function')
  return { session, view: api.kanban('t_1', 'f_1', 'f_2'), set: (next?: Access) => { current = next } }
}

test('A01 drops a card into the middle of another group with one reversible commit [cap:RT-20]', () => {
  const { session, view } = setup()
  expect(value(view.read())).toMatchObject([{ ids: ['r_2'] }, { ids: ['r_4', 'r_3'] }, { ids: [] }])
  const before = session.save()
  expect(view.move(1, 'r_2', 'o_2', 1)).toMatchObject({ revision: 2 })
  expect(value(view.read()).at(1)).toMatchObject({ label: 'Ready', ids: ['r_4', 'r_2', 'r_3'] })
  const saved = value(session.save())
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(saved)
  const copy = value(tables.open(saved, host()))
  expect(value(tables.authorize(copy, () => access).kanban('t_1', 'f_1', 'f_2').read())).toEqual(value(view.read()))
})

test('E03 rejects a stale drop after a concurrent rename and ignores a repeated position [cap:RT-20]', () => {
  const { session, view } = setup()
  value(session.edit([{ edit: 'renameOption', table: 't_1', field: 'f_1', option: 'o_2', label: 'Active' }]))
  expect(view.move(1, 'r_2', 'o_2', 1)).toMatchObject({ refused: 'changed_since' })
  value(view.move(2, 'r_2', 'o_2', 1))
  expect(value(view.read()).at(1)?.label).toBe('Active')
  expect(view.move(3, 'r_2', 'o_2', 1)).toBeUndefined()
  expect(session.revision).toBe(3)
})

test('A06 refuses mixed rank grants and never moves a hidden row [cap:RT-20]', () => {
  const { session, view, set } = setup()
  const before = session.save()
  expect(view.move(1, 'r_5', 'o_2', 1)).toMatchObject({ refused: 'not_allowed' })
  expect(view.move(1, 'r_2', 'o_8', 1)).toMatchObject({ refused: 'invalid' })
  expect(view.move(1, 'r_2', 'o_2', 3)).toMatchObject({ refused: 'invalid' })
  set({ role: 'editor', tables: [{ ...grant, write: ['f_1'] }] })
  expect(view.move(1, 'r_2', 'o_2', 1)).toMatchObject({ refused: 'not_allowed' })
  set()
  expect(view.read()).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(before)
})
