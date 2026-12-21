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
const grant = { table: 't_1', rows: ['r_2', 'r_3', 'r_4'], read: ['f_1', 'f_2'], write: ['f_1', 'f_2'] }
const access: Access = { role: 'editor', tables: [grant] }
function task(start: string, end: string): TableEdit {
  return { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: start }, { field: 'f_2', display: end }] }
}
function sample() {
  const session = tables.create('Schedule', host())
  value(session.edit([
    { edit: 'createTable', label: 'Tasks', fields: [
      { id: 'f_1', kind: 'date', required: true, label: 'Start' }, { id: 'f_2', kind: 'date', required: true, label: 'Finish' },
    ] },
    task('2024-02-28', '2024-03-01'), task('2024-02-29', '2024-03-01'), task('2024-03-02', '2024-03-02'),
  ]))
  let current: Access | undefined = access
  const api = tables.authorize(session, () => current)
  expect(api.schedule).toBeTypeOf('function')
  return { session, view: api.schedule('t_1', 'f_1', 'f_2'), set: (next?: Access) => { current = next } }
}
const links = [{ from: 'r_2', to: 'r_3', lag: 1 }, { from: 'r_3', to: 'r_4', lag: 0 }]

test('A01 clips overlapping tasks, resizes record dates and restores the timeline [cap:RT-24] [cap:RT-27]', () => {
  const { view, session } = sample()
  const before = session.save()
  expect(value(view.window('2024-02-29', '2024-03-02'))).toEqual([
    { id: 'r_2', lane: 0, offset: 0, days: 2 }, { id: 'r_3', lane: 1, offset: 0, days: 2 }, { id: 'r_4', lane: 0, offset: 2, days: 1 },
  ])
  value(view.resize(1, 'r_2', '2024-02-28', '2024-03-03'))
  const resized = value(session.save())
  expect(value(value(tables.open(resized, host())).page('t_1')).rows.at(0)?.cells.at(1)?.display).toBe('2024-03-03')
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(resized)
})

test('F09 shifts a whole span across midnight and a leap day with the supplied offset [cap:RT-21] [cap:RT-27]', () => {
  const { session, view } = sample()
  value(view.drop(1, 'r_2', '2024-03-01T00:15:00Z', -60))
  expect(value(session.page('t_1')).rows.at(0)?.cells.map(cell => cell.display)).toEqual(['2024-02-29', '2024-03-02'])
  value(view.drop(2, 'r_2', '2024-03-01T00:15:00Z', 60))
  expect(value(session.page('t_1')).rows.at(0)?.cells.map(cell => cell.display)).toEqual(['2024-03-01', '2024-03-03'])
  value(view.drop(3, 'r_2', '2024-03-11T04:30:00Z', -240))
  expect(value(session.page('t_1')).rows.at(0)?.cells.map(cell => cell.display)).toEqual(['2024-03-11', '2024-03-13'])
})

test('T01 previews successor drift and preserves the prior schedule baseline [cap:RT-25] [cap:RT-26]', () => {
  const { view, session } = sample()
  const baseline = value(view.baseline())
  const old = session.save()
  const plan = value(view.preview(links))
  expect(plan.changes).toEqual([{ id: 'r_3', start: '2024-03-03', end: '2024-03-04' }, { id: 'r_4', start: '2024-03-05', end: '2024-03-05' }])
  expect(session.save()).toEqual(old)
  value(view.commit(plan))
  expect(value(view.drift(baseline))).toEqual([{ id: 'r_2', startDays: 0, endDays: 0 }, { id: 'r_3', startDays: 3, endDays: 3 }, { id: 'r_4', startDays: 3, endDays: 3 }])
  expect(view.commit(plan)).toMatchObject({ refused: 'changed_since' })
  value(session.undo())
  expect(value(view.drift(baseline)).every(item => item.startDays === 0 && item.endDays === 0)).toBe(true)
})

test('A06 rechecks visibility and field writes before applying schedule changes [cap:RT-25] [cap:RT-26] [cap:RT-24]', () => {
  const { view, session, set } = sample()
  const saved = session.save(), baseline = value(view.baseline()), plan = value(view.preview(links))
  set({ role: 'editor', tables: [{ ...grant, rows: ['r_2', 'r_3'] }] })
  expect(view.commit(plan)).toMatchObject({ refused: 'not_allowed' })
  expect(value(view.drift(baseline)).map(row => row.id)).toEqual(['r_2', 'r_3'])
  set({ role: 'editor', tables: [{ ...grant, write: ['f_1'] }] })
  expect(view.resize(1, 'r_3', '2024-02-28', '2024-03-03')).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(saved)
})

test('A09 refuses cycle, invalid interval and oversized timezone offset before editing [cap:RT-21] [cap:RT-24] [cap:RT-25]', () => {
  const { view, session } = sample()
  expect(view.preview([...links, { from: 'r_4', to: 'r_2', lag: 0 }])).toMatchObject({ refused: 'invalid' })
  expect(view.resize(1, 'r_2', '2024-03-02', '2024-03-01')).toMatchObject({ refused: 'invalid' })
  expect(view.drop(1, 'r_2', '2024-03-01T00:15:00Z', 841)).toMatchObject({ refused: 'invalid' })
  expect(session.revision).toBe(1)
})
