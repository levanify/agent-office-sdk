import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-05-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const create = { edit: 'createTable', label: 'Survey', fields: [
  { id: 'f_1', label: 'Amount', kind: 'currency', currency: 'EUR', precision: 3, required: false },
  { id: 'f_2', label: 'Date', kind: 'date', required: true },
  { id: 'f_3', label: 'Reviewed', kind: 'flag', required: false },
  { id: 'f_4', label: 'Stars', kind: 'rating', maximum: 5, required: false },
  { id: 'f_5', label: 'Item', kind: 'barcode', symbology: 'ean13', required: false },
  { id: 'f_6', label: 'Time', kind: 'duration', required: false },
] } satisfies TableEdit

function add(amount: string | null, day: string, flag: string | null, duration: string): TableEdit {
  return { edit: 'addRecord', table: 't_1', values: [
    { field: 'f_1', display: amount }, { field: 'f_2', display: day }, { field: 'f_3', display: flag },
    { field: 'f_4', display: '5' }, { field: 'f_5', display: '0036000291452' }, { field: 'f_6', display: duration },
  ] }
}
function sample() {
  const session = tables.create('Survey', host())
  expect(session.edit([create])).toMatchObject({ revision: 1 })
  value(session.edit([
    add('9007199254740992.002', '2024-02-29', 'false', '25:15:01'),
    add('9007199254740992.001', '2024-03-01', 'false', '3:00:59'),
    add('9007199254740992.001', '2024-01-01', null, '0:05:00'),
    add(null, '2024-01-02', 'true', '1:00:00'),
  ]))
  return session
}

test('F09 orders exact currency by date within a tie and leaves null last [cap:RT-02] [cap:RT-32]', () => {
  const session = sample()
  const rows = value(session.query('t_1', { order: [{ field: 'f_1', direction: 'asc' }, { field: 'f_2', direction: 'asc' }] }))
  expect(rows.map(row => row.id)).toEqual(['r_4', 'r_3', 'r_2', 'r_5'])
  expect(rows.at(0)?.cells.at(0)).toMatchObject({ display: '9007199254740992.001', kind: 'currency' })
})

test('A02 preserves leading zeroes, a false flag and bounded ratings across sessions [cap:RT-09] [cap:RT-04]', () => {
  const session = sample()
  const reopened = value(tables.open(value(session.save()), host()))
  const page = value(reopened.page('t_1'))
  expect(page.rows.at(0)?.cells.slice(2, 5)).toMatchObject([{ value: false }, { value: 5 }, { value: '0036000291452' }])
  expect(page.rows.at(2)?.cells.at(2)?.value).toBeNull()
  value(reopened.edit([{ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_3', display: 'true' }]))
  expect(value(reopened.page('t_1')).rows.at(0)?.cells.at(2)?.value).toBe(true)
})

test('A09 rejects invalid scalars without changing the saved table [cap:RT-02] [cap:RT-04] [cap:RT-09] [cap:RT-10]', () => {
  const session = sample()
  const before = session.save()
  for (const [index, display] of ['3.1234', '2023-02-29', '1', '6', '0036000291453', '2:60:00'].entries()) {
    expect(session.edit([{ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_' + (index + 1), display }])).toMatchObject({ refused: 'invalid' })
  }
  expect(session.save()).toEqual(before)
})

test('T01 combines typed predicates and restores every row after clearing [cap:RT-31]', () => {
  const session = sample()
  const rows = value(session.query('t_1', { where: { all: [
    { field: 'f_3', equals: false }, { any: [{ field: 'f_2', equals: '2024-03-01' }, { field: 'f_1', equals: null }] },
  ] } }))
  expect(rows.map(row => row.id)).toEqual(['r_3'])
  expect(value(session.query('t_1', {}))).toHaveLength(4)
  expect(session.query('t_1', { where: { field: 'f_3', equals: 'false' } })).toMatchObject({ refused: 'invalid' })
})

test('F09 reconciles grouped elapsed seconds beyond one day and separates null from false [cap:RT-33] [cap:RT-10]', () => {
  const session = sample()
  const groups = value(session.group('t_1', {}, ['f_3'], 'f_6'))
  expect(groups).toMatchObject([
    { key: false, ids: ['r_2', 'r_3'], seconds: 101760 },
    { key: null, ids: ['r_4'], seconds: 300 },
    { key: true, ids: ['r_5'], seconds: 3600 },
  ])
})
