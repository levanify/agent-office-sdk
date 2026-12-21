import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { consolidate, records, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const name = { field: 'f_1', display: 'Alpha' }
const memo = { field: 'f_2', display: 'First' }
const inbound = { edit: 'syncRecord', source: 'partner', key: '007', table: 't_1', watermark: 1, values: [name, memo] } satisfies TableEdit
const local = { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_1', display: 'Beta' } satisfies TableEdit
function setup() {
  expect(records.listed('syncRecord')?.role).toBe('editor')
  const session = tables.create('Sync', host())
  value(session.edit([{ edit: 'createTable', label: 'Projects', fields: [
    { id: 'f_1', label: 'Name', kind: 'text', required: true },
    { id: 'f_2', label: 'Memo', kind: 'text', required: false },
  ] }, inbound]))
  return session
}

test('A07 deduplicates retries after reopen and retains identity through a tombstone [cap:RT-52]', () => {
  const session = setup()
  const before = value(session.save())
  const reopened = value(tables.open(before, host()))
  value(reopened.edit([inbound]))
  expect(reopened.save()).toEqual(before)
  expect(reopened.edit([{ ...inbound, values: [{ ...name, display: 'Other' }] }])).toMatchObject({ refused: 'changed_since' })
  value(reopened.edit([{ ...inbound, watermark: 2, values: null }]))
  expect(value(reopened.page('t_1')).rows).toEqual([])
  expect(reopened.edit([inbound])).toMatchObject({ refused: 'changed_since' })
  value(reopened.edit([{ ...inbound, watermark: 3 }]))
  expect(value(reopened.page('t_1')).rows).toMatchObject([{ id: 'r_2' }])
})

test('A01 merges disjoint changes and avoids an echo on remote acknowledgement [cap:RT-53]', () => {
  const session = setup()
  value(session.edit([local]))
  const before = session.save()
  const changed = { ...memo, display: 'Second' }
  value(session.edit([{ ...inbound, watermark: 2, values: [name, changed] }]))
  expect(value(session.page('t_1')).rows).toMatchObject([{ cells: [{ value: 'Beta' }, { value: 'Second' }] }])
  expect(session.outgoing('t_1', 'partner', '007')).toEqual([{ field: 'f_1', display: 'Beta' }])
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  value(session.edit([{ ...inbound, watermark: 3, values: [{ ...name, display: 'Beta' }, changed] }]))
  expect(session.outgoing('t_1', 'partner', '007')).toEqual([])
})

test('E03 refuses concurrent changes to the same field and stale deletes [cap:RT-52] [cap:RT-53]', () => {
  const session = setup()
  value(session.edit([local]))
  const before = session.save()
  expect(session.edit([{ ...inbound, watermark: 2, values: [{ ...name, display: 'Gamma' }, memo] }])).toMatchObject({ refused: 'changed_since' })
  expect(session.edit([{ ...inbound, watermark: 2, values: null }])).toMatchObject({ refused: 'changed_since' })
  expect(session.save()).toEqual(before)
})

test('T01 reports conflicting sources, field provenance and duplicate external keys [cap:RT-54]', () => {
  expect(consolidate).toBeTypeOf('function')
  const first = { source: 'one', key: '007', values: [name] }
  const second = { source: 'two', key: '007', values: [{ ...name, display: 'Other' }, memo] }
  expect(consolidate('007', [first, second])).toEqual({
    fields: [{ ...name, source: 'one' }, { ...memo, source: 'two' }],
    conflicts: [{ field: 'f_1', source: 'two', display: 'Other' }],
  })
  expect(consolidate('007', [first, first])).toMatchObject({ refused: 'invalid' })
})
