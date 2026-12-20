import { isRefusal, type CellReply, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const map = [{ column: 0, field: 'f_2' }, { column: 1, field: 'f_1' }, { column: 2, field: 'f_3' }]
function example() {
  expect(tables.importXlsx).toBeTypeOf('function')
  const session = tables.create('Orders', host())
  value(session.edit([{ edit: 'createTable', label: 'Orders', fields: [
    { id: 'f_1', label: 'Units', kind: 'decimal', precision: 2, unit: 'kg', required: true },
    { id: 'f_2', label: 'Label', kind: 'text', required: true },
    { id: 'f_3', label: 'Paid', kind: 'flag', required: false },
  ] }]))
  const cells: CellReply[][] = [
    [{ state: 'typed', value: 12 }, { state: 'calculated', value: 2.5 }, { state: 'typed', value: true }],
    [{ state: 'typed', value: 13 }, { state: 'saved', value: 1 }, { state: 'empty' }],
  ]
  const grant = { role: 'editor', table: 't_1', source: 'a_2', revision: 3, append: true, read: () => ({ cells }) }
  return { session, cells, grant, job: tables.importXlsx(session, () => grant) }
}

test('A01 previews inferred XLSX types and conversion warnings then appends once with undo and redo [cap:RT-49]', () => {
  const { job, session } = example()
  const before = session.save()
  const preview = value(job.preview(map))
  expect(preview).toMatchObject({ rows: 2, inferred: ['decimal', 'decimal', 'flag'], errors: [], warnings: [
    { row: 0, column: 0, reason: 'coercion' }, { row: 1, column: 0, reason: 'coercion' }, { row: 1, column: 1, reason: 'cached' },
  ] })
  expect(session.save()).toEqual(before)
  expect(job.commit({ ...preview })).toMatchObject({ refused: 'not_allowed' })
  expect(job.commit(preview)).toMatchObject({ revision: 2 })
  expect(job.commit(preview)).toMatchObject({ refused: 'not_allowed' })
  const after = value(session.save())
  expect(value(tables.open(after, host())).page('t_1')).toMatchObject({ rows: [
    { cells: [{ display: '2.5' }, { display: '12' }, { value: true }] },
    { cells: [{ display: '1' }, { display: '13' }, { value: null }] },
  ] })
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(after)
})

test('A09 reports formula and conversion failures by cell and rejects broken mappings without writing [cap:RT-49]', () => {
  const { job, session, cells } = example()
  const before = session.save()
  cells[1] = [{ state: 'typed', value: '2024-02-29' }, { state: 'typed', value: 'unknown' }, { state: 'missing' }]
  const preview = value(job.preview(map))
  expect(preview.errors).toEqual([{ row: 1, column: 1, reason: 'invalid' }, { row: 1, column: 2, reason: 'unavailable' }])
  expect(job.commit(preview)).toMatchObject({ refused: 'invalid' })
  expect(job.preview(map.slice(1))).toMatchObject({ refused: 'invalid' })
  expect(job.preview([...map, { column: 1, field: 'f_2' }])).toMatchObject({ refused: 'invalid' })
  cells[0] = [{ state: 'empty' }]
  expect(job.preview(map)).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(before)
})

test('A06 refuses a replaced source, changed contents, lost grant or stale target before XLSX commit [cap:RT-49]', () => {
  const { job, session, grant, cells } = example()
  const source = value(job.preview(map))
  grant.source = 'a_3'
  expect(job.commit(source)).toMatchObject({ refused: 'changed_since' })
  const data = value(job.preview(map))
  cells.reverse()
  expect(job.commit(data)).toMatchObject({ refused: 'changed_since' })
  const denied = value(job.preview(map))
  grant.append = false
  expect(job.commit(denied)).toMatchObject({ refused: 'not_allowed' })
  grant.append = true
  const stale = value(job.preview(map))
  value(session.edit([{ edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: '1' }, { field: 'f_2', display: 'manual' }] }]))
  expect(job.commit(stale)).toMatchObject({ refused: 'changed_since' })
  expect(value(session.page('t_1')).rows).toHaveLength(1)
})
