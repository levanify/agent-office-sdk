import { OpenArtifact, isRefusal, type Context, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { records, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

const now = '2026-02-12T00:00:00Z'
function host() {
  let seq = 0
  const context = (): Context => ({ ids: { next: () => String(++seq) }, now, author: 'u_1', linked: () => undefined, upload: () => undefined })
  return { context }
}
const create = { edit: 'createTable', label: 'People', fields: [
  { id: 'f_1', label: 'Email', kind: 'email', required: true },
  { id: 'f_2', label: 'Memo', kind: 'text', required: false },
] } satisfies TableEdit
const add = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'A@EXAMPLE.org' }] } satisfies TableEdit
const patch = { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_2', display: '叔, "B"\nC' } satisfies TableEdit
const remove = { edit: 'deleteRecord', table: 't_1', record: 'r_2' } satisfies TableEdit

test('A01 restores typed contacts across deletion, undo and redo [cap:RT-01] [cap:RT-51]', () => {
  expect(records?.listed('addRecord')?.role).toBe('editor')
  const session = tables.create('Base', host())
  value(session.edit([create, add, patch]))
  const before = session.save()
  value(session.edit([remove]))
  expect(value(session.page('t_1')).rows).toEqual([])
  value(session.undo())
  expect(session.save()).toEqual(before)
  expect(value(session.page('t_1')).rows).toMatchObject([{ id: 'r_2', cells: [{ value: 'A@example.org' }, { value: patch.display }] }])
  value(session.redo())
  expect(value(session.page('t_1')).rows).toEqual([])
})

test('A02 validates saved contacts and rejects corrupted rows on reopen [cap:RT-01] [cap:RT-51]', () => {
  expect(records?.name).toBe('records')
  const session = tables.create('Base', host())
  value(session.edit([create, add]))
  const saved = value(session.save())
  const other = value(tables.open(saved, host()))
  expect(other.save()).toEqual(saved)
  value(other.edit([patch]))
  expect(session.save()).toEqual(saved)
  const bad = textOfBytes(saved).replace('A@EXAMPLE.org', 'missing')
  expect(tables.open(bytesOfText(bad), host())).toMatchObject({ refused: 'invalid' })
})

test('A08 refuses a required contact clear and rolls back earlier patches [cap:RT-01] [cap:RT-51]', () => {
  expect(records?.listed('setField')?.role).toBe('editor')
  const session = tables.create('Base', host())
  value(session.edit([create, add]))
  const before = session.save()
  expect(session.edit([patch, { ...patch, field: 'f_1', display: null }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([patch, { ...patch, table: 't_9' }])).toMatchObject({ refused: 'deleted' })
  expect(session.save()).toEqual(before)
})

test('T03 pins pages to the session, table and revision [cap:RT-51]', () => {
  expect(records?.name).toBe('records')
  const session = tables.create('Base', host())
  value(session.edit([create, add, add, create]))
  const first = value(session.page('t_1', 1))
  expect(first.rows).toMatchObject([{ id: 'r_2' }])
  expect(first.next).toBeDefined()
  expect(value(session.page('t_1', 1, first.next)).rows).toMatchObject([{ id: 'r_3' }])
  expect(session.page('t_4', 1, first.next)).toMatchObject({ refused: 'changed_since' })
  const other = tables.create('Other', host())
  value(other.edit([create, add]))
  expect(other.page('t_1', 1, first.next)).toMatchObject({ refused: 'changed_since' })
  value(session.edit([patch]))
  expect(session.page('t_1', 1, first.next)).toMatchObject({ refused: 'changed_since' })
  expect(session.page('t_1', 501)).toMatchObject({ refused: 'invalid' })
})

test('E08 merges disjoint record fields and undoes just one change [cap:RT-41]', () => {
  expect(records?.listed('setField')?.role).toBe('editor')
  const context = host().context(), settle = { now, fresh: 'no' } satisfies import('@office/core').SettleContext
  const base = new OpenArtifact(records, records.empty('Base'))
  base.request([create, add], context, settle)
  const left = new OpenArtifact(records, base.save()), right = new OpenArtifact(records, base.save())
  const a = left.request([patch], context, settle)
  const b = right.request([{ ...patch, field: 'f_1', display: 'new@example.org' }], context, settle)
  const deleted = base.request([remove], context, settle)
  if ('refusal' in a || 'refusal' in b || 'refusal' in deleted) throw new Error('Edit failed')
  expect(left.clashes(a.touched, b.touched)).toBe(false)
  expect(left.clashes(a.touched, deleted.touched)).toBe(true)
  expect(left.accept(a.edits, settle)).toMatchObject({ refusal: { refused: 'changed_since' } })
  const expected = right.save()
  left.accept(b.edits, settle)
  right.accept(a.edits, settle)
  expect(left.save()).toEqual(right.save())
  expect(left.accept(a.undo, settle, {}, 'undo')).toHaveProperty('edits')
  expect(left.save()).toEqual(expected)
})

test('F09 exports the selected record and column order with literal CSV escaping [cap:RT-50]', () => {
  expect(records?.name).toBe('records')
  const session = tables.create('Base', host())
  value(session.edit([create, add, add, patch]))
  const csv = session.csv('t_1', ['r_3', 'r_2'], ['f_2', 'f_1'])
  expect(textOfBytes(value(csv))).toBe('Memo,Email\r\n,A@EXAMPLE.org\r\n"叔, ""B""\nC",A@EXAMPLE.org\r\n')
  expect(session.csv('t_1', ['r_3', 'r_3'], ['f_2'])).toMatchObject({ refused: 'invalid' })
  expect(session.csv('t_1', ['r_9'], ['f_2'])).toMatchObject({ refused: 'deleted' })
})
