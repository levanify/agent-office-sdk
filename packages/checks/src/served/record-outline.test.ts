import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('A02 moves a collapsed subtree and keeps flat and outline orders separate after reopening [cap:RT-14] [cap:RT-23] [cap:CMD-RECORDS-MOVE-RECORD] [cap:CMD-RECORDS-COLLAPSE-RECORD]', () => {
  const flags = { scalarFields: true, recordOutlines: true }
  const provider = contactTables(flags)
  const file = provider.open(provider.empty('Schedule'))
  const now = '2026-01-01T00:00:00Z'
  let key = 0
  const context = {
    author: 'u_1',
    ids: { next: () => String(++key) },
    now,
    linked: () => undefined,
    upload: () => undefined,
  }
  const settle = { now, fresh: 'no' } as const
  const table = 't_1'
  const create = {
    edit: 'createTable',
    label: 'Team',
    fields: [{ id: 'f_1', label: 'Name', kind: 'text', required: true }],
  }
  const add = (display: string) => ({ edit: 'addRecord', table, values: [{ field: 'f_1', display }] })
  expect(file.request([create, ...['A', 'B', 'C', 'D'].map(add)], context, settle)).toHaveProperty('edits')
  const move = (record: string, parent: string | null, position = 0) => ({
    edit: 'moveRecord',
    table,
    record,
    parent,
    position,
  })
  const fold = (collapsed: boolean) => ({ edit: 'collapseRecord', table, record: 'r_2', collapsed })
  expect(
    file.request([move('r_4', 'r_2'), move('r_5', 'r_2'), fold(true), move('r_2', 'r_3')], context, settle),
  ).toHaveProperty('edits')
  const copy = provider.open(file.save())
  const request = { what: 'object', place: table, after: undefined, limit: 4, role: 'viewer' } as const
  const outline = { ...request, recordGrid: { columns: ['f_1'], frozen: 0, outline: true } } as const
  expect(copy.read(request)).toMatchObject({ objects: [{ id: 'r_2' }, { id: 'r_3' }, { id: 'r_4' }, { id: 'r_5' }] })
  expect(copy.read(outline)).toMatchObject({
    objects: [
      { id: 'r_3', record: { outline: { parent: null, depth: 0, position: 0, collapsed: false, children: 1 } } },
      { id: 'r_2', record: { outline: { parent: 'r_3', depth: 1, position: 0, collapsed: true, children: 2 } } },
    ],
  })
  expect(copy.request([move('r_3', 'r_4')], context, settle)).toMatchObject({
    index: 0,
    refusal: { refused: 'invalid' },
  })
  expect(copy.save()).toEqual(file.save())
  expect(copy.request([fold(false)], context, settle)).toHaveProperty('edits')
  expect(copy.read({ ...outline, after: '2', limit: 2 })).toMatchObject({
    objects: [
      { id: 'r_5', record: { outline: { parent: 'r_2', depth: 2, position: 0 } } },
      { id: 'r_4', record: { outline: { parent: 'r_2', depth: 2, position: 1 } } },
    ],
  })
  for (const flat of [contactTables(), contactTables({ scalarFields: true })]) {
    expect(flat.readOffice(copy.save(), 'Team.records')).toHaveProperty('refused', 'invalid')
    expect(flat.open(flat.empty('Team')).read(outline)).toHaveProperty('refused')
    expect(flat.edits.some((x) => x.name === 'moveRecord' || x.name === 'collapseRecord')).toBe(false)
  }
})
