import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type Access, type GridSpec, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-05-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const grid = { version: 1, table: 't_1', columns: ['f_2', 'f_1'], frozen: 1 } satisfies GridSpec
function sample(size: number) {
  const session = tables.create('Grid', host())
  value(session.edit([{ edit: 'createTable', label: 'Plan', fields: [
    { id: 'f_1', label: 'Name', kind: 'text', required: true },
    { id: 'f_2', label: 'Owner', kind: 'text', required: false },
    { id: 'f_3', label: 'Note', kind: 'text', required: false },
  ] }]))
  const ids = Array.from({ length: size }, (_, i) => 'r_' + (i + 2))
  for (let i = 0; i < size; i += 500) {
    value(session.edit(ids.slice(i, i + 500).map((id): TableEdit => ({
      edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: id }, { field: 'f_2', display: 'Team' }, { field: 'f_3', display: 'Internal' }],
    }))))
  }
  let access: Access | undefined = { role: 'editor', tables: [{ table: 't_1', rows: ids, read: ['f_1', 'f_2'], write: ['f_2'] }] }
  const api = tables.authorize(session, () => access)
  expect(api.grid).toBeTypeOf('function')
  return { api, session, close: () => { access = undefined } }
}

test('T01 edits an anchored row among two thousand records without changing the grid viewport [cap:RT-19]', () => {
  const { api, session } = sample(2000)
  const view = value(api.grid(grid))
  const page = value(view.scroll('r_1234', 8, 10))
  expect(page).toMatchObject({ offset: 8, frozen: 1, revision: session.revision })
  expect(page.rows).toHaveLength(10)
  expect(page.rows.at(0)).toMatchObject({ id: 'r_1234', cells: [{ field: 'f_2', display: 'Team' }, { field: 'f_1', display: 'r_1234' }] })
  value(view.edit(page.revision, 'r_1234', 'f_2', 'New'))
  expect(view.edit(page.revision, 'r_1234', 'f_2', 'Old')).toMatchObject({ refused: 'changed_since' })
  const updated = value(view.read())
  expect(updated.offset).toBe(8)
  expect(updated.rows.at(0)?.cells.at(0)?.display).toBe('New')
  expect(value(view.next()).rows.at(0)?.id).toBe('r_1244')
})

test('R01 separates record detail order from another open grid [cap:RT-39] [cap:RT-19]', () => {
  const { api } = sample(3)
  const first = value(api.grid(grid)), second = value(api.grid({ ...grid, columns: ['f_1'] }))
  expect(value(first.detail('r_2'))).toMatchObject([{ fields: [{ label: 'Owner' }, { label: 'Name' }] }])
  expect(value(second.detail('r_2'))).toMatchObject([{ fields: [{ label: 'Name' }] }])
  expect(first.detail('r_7')).toMatchObject({ refused: 'not_allowed' })
})

test('A02 reopens a custom detail layout with independent section order [cap:RT-39-EXT] [cap:RT-39]', () => {
  const { api, session } = sample(3)
  const before = session.save()
  const first = value(api.grid({ ...grid, detail: [{ label: 'Story', fields: ['f_1'] }, { label: 'People', fields: ['f_2'] }] }))
  const saved = first.save()
  const restored = value(api.openGrid(saved))
  expect(value(restored.detail('r_2'))).toMatchObject([
    { label: 'Story', fields: [{ label: 'Name', display: 'r_2' }] },
    { label: 'People', fields: [{ label: 'Owner', display: 'Team' }] },
  ])
  expect(value(restored.read()).rows.at(0)?.cells.at(0)?.field).toBe('f_2')
  expect(session.save()).toEqual(before)
})

test('A06 revokes a live grid and refuses hidden detail fields [cap:RT-39-EXT] [cap:RT-19]', () => {
  const { api, close } = sample(2)
  const view = value(api.grid(grid))
  expect(api.grid({ ...grid, columns: ['f_1', 'f_1'] })).toMatchObject({ refused: 'invalid' })
  expect(api.grid({ ...grid, frozen: 3 })).toMatchObject({ refused: 'invalid' })
  expect(api.grid({ ...grid, detail: [{ label: 'Private', fields: ['f_3'] }] })).toMatchObject({ refused: 'not_allowed' })
  expect(view.scroll('r_2', 0, 501)).toMatchObject({ refused: 'invalid' })
  close()
  expect(view.read()).toMatchObject({ refused: 'not_allowed' })
  expect(view.detail('r_2')).toMatchObject({ refused: 'not_allowed' })
})
