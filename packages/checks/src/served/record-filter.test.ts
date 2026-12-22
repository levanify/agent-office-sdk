import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('T01 distinguishes an unset flag from false before projecting filtered names [cap:RT-31]', () => {
  const provider = contactTables({ scalarFields: true })
  const file = provider.open(provider.empty('Queue'))
  let key = 0
  const now = '2026-01-01T00:00:00Z'
  const commands = [
    {
      edit: 'createTable',
      label: 'Names',
      fields: [
        { id: 'f_1', kind: 'text', label: 'Name', required: true },
        { id: 'f_2', kind: 'flag', label: 'Paid', required: false },
      ],
    },
    ...['false', null, 'true', 'false'].map((display, i) => ({
      edit: 'addRecord',
      table: 't_1',
      values: [
        { field: 'f_1', display: String(i) },
        { field: 'f_2', display },
      ],
    })),
  ]
  expect(
    file.request(
      commands,
      { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
      { now, fresh: 'no' },
    ),
  ).toHaveProperty('edits')
  const prior = file.save()
  const read = {
    what: 'object',
    place: 't_1',
    after: undefined,
    limit: 10,
    role: 'viewer',
    recordGrid: { columns: ['f_1'], frozen: 0 },
  } as const
  const clause = { field: 'f_2', equals: false }
  const rows = file.read({ ...read, recordFilter: { mode: 'all', clauses: [clause] } })
  expect('objects' in rows ? rows.objects.map((item) => item.text) : []).toEqual(['0', '3'])
  const missing = file.read({ ...read, recordFilter: { mode: 'all', clauses: [{ ...clause, equals: null }] } })
  expect(missing).toMatchObject({ objects: [{ text: '1' }] })
  expect(
    file.read({ ...read, recordFilter: { mode: 'any', clauses: [{ ...clause, equals: 'false' }] } }),
  ).toHaveProperty('refused', 'invalid')
  expect(file.save()).toEqual(prior)
})
