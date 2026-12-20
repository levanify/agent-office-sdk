import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { records, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let next = 0
  return { context: () => ({ ids: { next: () => String(++next) }, author: 'u_1', linked: () => undefined, upload: () => undefined, now: '2026-01-01T00:00:00Z' }) }
}
function move(record: string, parent: string | null, position: number): TableEdit {
  return { edit: 'moveRecord', table: 't_1', record, parent, position }
}
function sample() {
  expect(records.listed('moveRecord')?.role).toBe('editor')
  const session = tables.create('Outline', host())
  value(session.edit([
    { edit: 'createTable', label: 'Plan', fields: [{ id: 'f_1', label: 'Task', kind: 'text', required: true }] },
    ...['Phase', 'Review', 'Plan', 'Build', 'Ship'].map((display): TableEdit => ({ edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display }] })),
  ]))
  value(session.edit([move('r_4', 'r_2', 0), move('r_5', 'r_2', 0), move('r_6', 'r_4', 0)]))
  return session
}

test('A01 moves a subtree across parents without changing sibling order or row data [cap:RT-14]', () => {
  const session = sample()
  const before = session.save(), flat = session.page('t_1')
  value(session.edit([move('r_2', 'r_3', 0)]))
  expect(value(session.outline('t_1')).map(row => [row.id, row.depth])).toEqual([
    ['r_3', 0], ['r_2', 1], ['r_5', 2], ['r_4', 2], ['r_6', 3],
  ])
  expect(session.page('t_1')).toEqual(flat)
  const after = session.save()
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(after)
})

test('A02 persists nested expansion choices while moving a collapsed parent [cap:RT-23] [cap:RT-14]', () => {
  const session = sample()
  const collapse = { edit: 'collapseRecord', table: 't_1', record: 'r_2', collapsed: true } satisfies TableEdit
  value(session.edit([{ ...collapse, record: 'r_4' }, collapse, move('r_2', 'r_3', 0)]))
  const copy = value(tables.open(value(session.save()), host()))
  expect(value(copy.outline('t_1'))).toMatchObject([{ id: 'r_3' }, { id: 'r_2', collapsed: true }])
  value(copy.edit([{ ...collapse, collapsed: false }]))
  expect(value(copy.outline('t_1')).map(row => row.id)).toEqual(['r_3', 'r_2', 'r_5', 'r_4'])
  value(copy.edit([{ ...collapse, record: 'r_4', collapsed: false }]))
  expect(value(copy.outline('t_1')).at(-1)).toMatchObject({ id: 'r_6', depth: 3 })
  expect(value(session.outline('t_1'))).toHaveLength(2)
})

test('A09 rejects cycles, out of range positions and removal of linked parents atomically [cap:RT-14] [cap:RT-23]', () => {
  const session = sample()
  const before = session.save()
  for (const edit of [move('r_2', 'r_6', 0), move('r_2', 'r_2', 0), move('r_4', null, 4)]) {
    expect(session.edit([{ edit: 'collapseRecord', table: 't_1', record: 'r_3', collapsed: true }, edit])).toMatchObject({ refused: 'invalid' })
  }
  expect(session.edit([move('r_2', 'r_9', 0)])).toMatchObject({ refused: 'deleted' })
  expect(session.edit([{ edit: 'deleteRecord', table: 't_1', record: 'r_2' }])).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(before)
})
