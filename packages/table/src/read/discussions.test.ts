import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { records, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const values = [{ field: 'f_1', display: 'Plan' }, { field: 'f_2', display: 'Memo' }]
const row = { edit: 'addRecord', table: 't_1', values } satisfies TableEdit
const note = { edit: 'addComment', at: 't_1/r_2', text: 'Review' } satisfies TableEdit
const remote = { edit: 'syncRecord', table: 't_1', source: 'partner', key: '17', watermark: 1, values } satisfies TableEdit
function example() {
  expect(records.listed('addComment')?.role).toBe('commenter')
  const session = tables.create('Tasks', host())
  value(session.edit([{ edit: 'createTable', label: 'List', fields: [
    { id: 'f_1', label: 'Name', kind: 'text', required: true }, { id: 'f_2', label: 'Memo', kind: 'text', required: true },
  ] }, row, remote, note, { ...note, at: 't_1/r_2/f_2', text: 'Field' }]))
  return session
}

test('A02 reopens row and field discussions after a reorder and a cell edit [cap:RT-42]', () => {
  const session = example()
  value(session.edit([{ edit: 'moveRecord', table: 't_1', parent: null, position: 0, record: 'r_3' },
    { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_2', display: 'Changed' },
    { edit: 'replyToComment', comment: 'm_5', text: 'Done' }, { edit: 'resolveComment', comment: 'm_5' }]))
  const reopened = value(tables.open(value(session.save()), host()))
  expect(reopened.outline('t_1')).toMatchObject([{ id: 'r_3' }, { id: 'r_2' }])
  const view = tables.authorize(reopened, () => ({ role: 'viewer', tables: [{ table: 't_1', rows: ['r_2', 'r_3'], read: ['f_1', 'f_2'], write: [] }] }))
  expect(view.discussions('t_1', 'r_2')).toMatchObject([{ id: 'm_4', at: note.at }, { id: 'm_5', open: false, replies: [{ text: 'Done' }] }])
  expect(view.discussions('t_1', 'r_3')).toEqual([])
})

test('A06 applies fresh row and field permissions to every thread read [cap:RT-42]', () => {
  const session = example()
  let read = ['f_1'], rows = ['r_2']
  const view = tables.authorize(session, () => ({ role: 'viewer', tables: [{ table: 't_1', rows, read, write: [] }] }))
  expect(view.discussions('t_1', 'r_2')).toMatchObject([{ text: 'Review' }])
  read = ['f_2']
  expect(view.discussions('t_1', 'r_2')).toHaveLength(2)
  rows = ['r_3']
  expect(view.discussions('t_1', 'r_2')).toMatchObject({ refused: 'not_allowed' })
})

test('A01 prevents orphan threads through ordinary deletes and sync tombstones and reverses deletion [cap:RT-42]', () => {
  const session = example()
  const remove = { edit: 'deleteRecord', table: 't_1', record: 'r_2' } satisfies TableEdit
  expect(session.edit([remove])).toMatchObject({ refused: 'invalid' })
  value(session.edit([{ ...note, at: 't_1/r_3' }]))
  const before = session.save()
  expect(session.edit([{ ...remote, watermark: 2, values: null }])).toMatchObject({ refused: 'invalid' })
  value(session.edit([{ edit: 'deleteComment', comment: 'm_4' }, { edit: 'deleteComment', comment: 'm_5' }, remove]))
  const after = session.save()
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(after)
})

test('F03 rejects dangling record anchors and duplicate discussion IDs on reopen [cap:RT-42]', () => {
  const session = example()
  const text = textOfBytes(value(session.save()))
  for (const changed of [text.replace('m_5', 'm_4'), text.replace('t_1/r_2/f_2', 't_1/r_2/f_9')]) {
    expect(tables.open(bytesOfText(changed), host())).toMatchObject({ refused: 'invalid' })
  }
})
