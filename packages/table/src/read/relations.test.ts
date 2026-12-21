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
const link = { edit: 'setLinks', relation: 'l_7', source: 'r_3', targets: ['r_6', 'r_5'] } satisfies TableEdit
const remove = { edit: 'deleteRecord', table: 't_2', record: 'r_5' } satisfies TableEdit
function sample() {
  expect(records.listed('setLinks')?.role).toBe('editor')
  const session = tables.create('Work', host())
  value(session.edit([
    { edit: 'createTable', label: 'Projects', fields: [{ id: 'f_1', kind: 'text', label: 'Project', required: true }] },
    { edit: 'createTable', label: 'Tasks', fields: [{ id: 'f_1', kind: 'duration', label: 'Elapsed', required: false }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Alpha' }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Beta' }] },
    { edit: 'addRecord', table: 't_2', values: [{ field: 'f_1', display: '1:00:00' }] },
    { edit: 'addRecord', table: 't_2', values: [{ field: 'f_1', display: '0:45:00' }] },
    { edit: 'createRelation', sourceTable: 't_1', targetTable: 't_2', label: 'Tasks' }, link,
  ]))
  return session
}

test('A02 reopens ordered links and rebuilds reverse membership without copying rows [cap:RT-12] [cap:RT-13]', () => {
  const session = sample()
  const bytes = value(session.save())
  const other = value(tables.open(bytes, host()))
  expect(other.links('l_7', 'r_3', 'forward')).toEqual(['r_6', 'r_5'])
  expect(other.links('l_7', 'r_5', 'reverse')).toEqual(['r_3'])
  value(other.edit([{ ...link, targets: ['r_6'] }]))
  expect(other.links('l_7', 'r_5', 'reverse')).toEqual([])
  expect(session.save()).toEqual(bytes)
})

test('A08 rejects duplicate links, missing targets and deletion of referenced records [cap:RT-12] [cap:RT-13]', () => {
  const session = sample()
  const before = session.save()
  expect(session.edit([remove])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...link, targets: ['r_5', 'r_5'] }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...link, targets: [] }, { ...link, targets: ['r_9'] }])).toMatchObject({ refused: 'deleted' })
  expect(session.save()).toEqual(before)
  expect(session.links('l_7', 'r_5', 'reverse')).toEqual(['r_3'])
})

test('A01 undoes unlink and deletion as one transaction and restores the reverse index [cap:RT-12] [cap:RT-13]', () => {
  const session = sample()
  const before = session.save()
  value(session.edit([{ ...link, targets: [] }, remove]))
  value(session.undo())
  expect(session.save()).toEqual(before)
  expect(session.links('l_7', 'r_5', 'reverse')).toEqual(['r_3'])
  value(session.redo())
  expect(session.links('l_7', 'r_3', 'forward')).toEqual([])
})

test('A01 recomputes linked cells, distinct counts and elapsed seconds after edits and relinking [cap:RT-15] [cap:RT-16] [cap:RT-17]', () => {
  const session = sample()
  const read = (source: string) => session.related('l_7', source, 'f_1')
  expect(read('r_3')).toMatchObject({ values: [2700, 3600], count: 2, seconds: 6300 })
  expect(read('r_4')).toMatchObject({ values: [], count: 0, seconds: 0 })
  value(session.edit([{ edit: 'setField', table: 't_2', record: 'r_6', field: 'f_1', display: '2:00:00' }]))
  expect(read('r_3')).toMatchObject({ values: [7200, 3600], seconds: 10800 })
  value(session.edit([{ ...link, targets: ['r_6'] }, { ...link, source: 'r_4', targets: ['r_5'] }]))
  expect(read('r_3')).toMatchObject({ count: 1, seconds: 7200 })
  expect(read('r_4')).toMatchObject({ count: 1, seconds: 3600 })
  value(session.undo())
  expect(read('r_3')).toMatchObject({ count: 2, seconds: 10800 })
  value(session.redo())
  expect(read('r_3')).toMatchObject({ count: 1, seconds: 7200 })
})
