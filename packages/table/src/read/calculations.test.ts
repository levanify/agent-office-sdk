import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { records, tables, type Access, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const link = { edit: 'setLinks', relation: 'l_7', source: 'r_3', targets: ['r_6', 'r_5'] } satisfies TableEdit
const calculation = {
  edit: 'setCalculations', table: 't_1', columns: [
    { id: 'd_5', label: 'Combined', kind: 'add', left: 'd_4', right: 'd_2' },
    { id: 'd_4', label: 'Twice', kind: 'scale', source: 'd_2', factor: 2 },
    { id: 'd_1', label: 'Names', kind: 'lookup', relation: 'l_7', field: 'f_2' },
    { id: 'd_2', label: 'Elapsed', kind: 'sum', relation: 'l_7', field: 'f_1' },
    { id: 'd_3', label: 'Tasks', kind: 'count', relation: 'l_7' },
  ],
} satisfies TableEdit
function sample() {
  expect(records.listed('setCalculations')?.role).toBe('editor')
  const session = tables.create('Work', host())
  value(session.edit([
    { edit: 'createTable', label: 'Projects', fields: [{ id: 'f_1', kind: 'text', label: 'Project', required: true }] },
    { edit: 'createTable', label: 'Tasks', fields: [
      { id: 'f_1', kind: 'duration', label: 'Elapsed', required: false }, { id: 'f_2', kind: 'text', label: 'Task', required: false },
    ] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Alpha' }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Beta' }] },
    { edit: 'addRecord', table: 't_2', values: [{ field: 'f_1', display: '1:00:00' }, { field: 'f_2', display: 'First' }] },
    { edit: 'addRecord', table: 't_2', values: [{ field: 'f_1', display: '0:45:00' }] },
    { edit: 'createRelation', sourceTable: 't_1', targetTable: 't_2', label: 'Tasks' }, link, calculation,
  ]))
  return session
}

test('A02 reopens the dependency order and typed linked values without materializing totals [cap:RT-15-EXT] [cap:RT-16-EXT] [cap:RT-17-EXT] [cap:RT-18]', () => {
  const session = sample()
  const bytes = value(session.save()), other = value(tables.open(bytes, host()))
  expect(textOfBytes(bytes)).not.toContain('18900')
  expect(other.calculated('t_1', 'r_3')).toEqual([
    { id: 'd_5', kind: 'duration', value: 18900 }, { id: 'd_4', kind: 'duration', value: 12600 },
    { id: 'd_1', kind: 'lookup', fieldKind: 'text', value: [null, 'First'] },
    { id: 'd_2', kind: 'duration', value: 6300 }, { id: 'd_3', kind: 'count', value: 2 },
  ])
  expect(other.save()).toEqual(bytes)
})

test('A01 moves one linked task and updates both rollups and distinct counts [cap:RT-15-EXT] [cap:RT-16-EXT] [cap:RT-17-EXT]', () => {
  const session = sample()
  const read = (row: string) => value(session.calculated('t_1', row)).map(cell => cell.value)
  const before = session.save()
  expect(read('r_4')).toEqual([0, 0, [], 0, 0])
  value(session.edit([{ ...link, targets: ['r_5'] }, { ...link, source: 'r_4', targets: ['r_6'] }]))
  expect(read('r_3')).toEqual([10800, 7200, ['First'], 3600, 1])
  expect(read('r_4')).toEqual([8100, 5400, [null], 2700, 1])
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(read('r_4')).toEqual([8100, 5400, [null], 2700, 1])
})

test('A01 changes a dependent expression and restores its graph after cycle refusal [cap:RT-18]', () => {
  const session = sample()
  const replace = (source: string) => session.edit([{ ...calculation, columns: calculation.columns.map(c => c.kind === 'scale' ? { ...c, source, factor: 3 } : c) }])
  const total = () => value(session.calculated('t_1', 'r_3')).at(0)?.value
  const before = session.save()
  expect(replace('d_5')).toMatchObject({ refused: 'invalid' })
  expect(replace('d_9')).toMatchObject({ refused: 'invalid' })
  expect(replace('d_3')).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(before)
  value(replace('d_2'))
  expect(total()).toBe(25200)
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(total()).toBe(25200)
  value(session.edit([{ edit: 'setField', table: 't_2', record: 'r_5', field: 'f_1', display: '0:15:00' }]))
  expect(total()).toBe(14400)
})

test('A06 evaluates only granted expressions over currently visible links and fields [cap:RT-15-EXT] [cap:RT-16-EXT] [cap:RT-17-EXT] [cap:RT-18]', () => {
  const session = sample()
  const projects = { table: 't_1', rows: ['r_3'], read: ['f_1'], write: [], computed: ['d_2', 'd_3'] }
  const tasks = { table: 't_2', rows: ['r_6'], read: ['f_1'], write: [] }
  let grant: Access | undefined = { role: 'viewer', tables: [projects, tasks] }
  const api = tables.authorize(session, () => grant)
  expect(api.calculated('t_1', 'r_3')).toEqual([{ id: 'd_2', kind: 'duration', value: 2700 }, { id: 'd_3', kind: 'count', value: 1 }])
  expect(api.calculated('t_1', 'r_4')).toMatchObject({ refused: 'not_allowed' })
  grant = { role: 'viewer', tables: [{ ...projects, computed: ['d_5'] }, tasks] }
  expect(api.calculated('t_1', 'r_3')).toMatchObject({ refused: 'not_allowed' })
  grant = { role: 'viewer', tables: [{ ...projects, computed: ['d_1'] }, tasks] }
  expect(api.calculated('t_1', 'r_3')).toMatchObject({ refused: 'not_allowed' })
  grant = undefined
  expect(api.calculated('t_1', 'r_3')).toMatchObject({ refused: 'not_allowed' })
})

test('A09 rejects a text rollup, repeated definitions, unsafe totals and broken saved references [cap:RT-16-EXT] [cap:RT-17-EXT] [cap:RT-18]', () => {
  const session = sample()
  const bytes = value(session.save())
  expect(session.edit([{ ...calculation, columns: calculation.columns.map(c => c.kind === 'sum' ? { ...c, field: 'f_2' } : c) }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...calculation, columns: [...calculation.columns, ...calculation.columns] }])).toMatchObject({ refused: 'invalid' })
  const broken = textOfBytes(bytes).replace('"relation":"l_7"', '"relation":"l_9"')
  expect(tables.open(bytesOfText(broken), host())).toMatchObject({ refused: 'invalid' })
  value(session.edit([{ ...calculation, columns: calculation.columns.map(c => c.kind === 'scale' ? { ...c, factor: Number.MAX_SAFE_INTEGER } : c) }]))
  expect(session.calculated('t_1', 'r_3')).toMatchObject({ refused: 'invalid' })
})
