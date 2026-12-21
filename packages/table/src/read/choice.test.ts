import { isRefusal, type Refusal } from '@office/core'
import { textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { contactSchema, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-05-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const options = [{ id: 'o_1', label: 'Blue' }, { id: 'o_2', label: 'Gold' }]
const fields = [
  { id: 'f_1', kind: 'choice', label: 'Main', options, multiple: false, required: true },
  { id: 'f_2', kind: 'choice', label: 'Tags', options, multiple: true, required: false },
] as const
const rename = { edit: 'renameOption', table: 't_1', field: 'f_1', option: 'o_1', label: 'Sky, blue' } satisfies TableEdit
function sample() {
  const session = tables.create('Colors', host())
  expect(session.edit([{ edit: 'createTable', label: 'Colors', fields }])).toMatchObject({ revision: 1 })
  value(session.edit([{ edit: 'addRecord', table: 't_1', values: [
    { field: 'f_1', display: 'o_1' }, { field: 'f_2', display: 'o_2,o_1' },
  ] }]))
  return session
}

test('A01 renames options in one field at a time and restores both names on undo [cap:RT-03]', () => {
  const session = sample()
  const before = session.save()
  const rows = Array.from(session.reader?.tables.values() ?? []).flatMap(t => Array.from(t.rows.values()))
  value(session.edit([rename, { ...rename, field: 'f_2', label: 'Ocean' }]))
  expect(Array.from(session.reader?.tables.values() ?? []).flatMap(t => Array.from(t.rows.values()))).toEqual(rows)
  expect(value(session.query('t_1', { where: { field: 'f_1', equals: 'o_1' } }))).toMatchObject([{ cells: [
    { optionIds: ['o_1'], display: 'Sky, blue' }, { optionIds: ['o_2', 'o_1'], display: 'Gold, Ocean' },
  ] }])
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(value(session.page('t_1')).rows.at(0)?.cells.at(1)?.display).toBe('Gold, Ocean')
})

test('A02 reopens stable choice IDs and exports the current labels only [cap:RT-03]', () => {
  const session = sample()
  const copy = value(tables.open(value(session.save()), host()))
  value(session.edit([rename]))
  const reopened = value(tables.open(value(session.save()), host()))
  expect(textOfBytes(value(reopened.csv('t_1', ['r_2'], ['f_1', 'f_2'])))).toBe('Main,Tags\r\n"Sky, blue","Gold, Blue"\r\n')
  expect(value(copy.page('t_1')).rows.at(0)?.cells.at(0)?.display).toBe('Blue')
  expect(value(reopened.page('t_1')).rows.at(0)?.cells.at(1)?.value).toBe('o_2,o_1')
})

test('A09 rejects unknown selections, duplicates and malformed option definitions atomically [cap:RT-03]', () => {
  const session = sample()
  const before = session.save()
  expect(contactSchema([{ ...fields[0], options: [...options, ...options] }])).toMatchObject({ refused: 'invalid' })
  for (const display of ['o_1,o_2', 'o_9', 'Blue', null]) {
    expect(session.edit([rename, { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_1', display }])).toMatchObject({ refused: 'invalid' })
  }
  expect(session.edit([{ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_2', display: 'o_1,o_1' }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...rename, label: ' ' }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...rename, option: 'o_9' }])).toMatchObject({ refused: 'deleted' })
  expect(session.save()).toEqual(before)
})
