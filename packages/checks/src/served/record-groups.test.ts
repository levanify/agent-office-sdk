import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('F09 totals elapsed hours across private pages with a nullable group key [cap:RT-10] [cap:RT-33]', () => {
  const provider = contactTables({ scalarFields: true })
  const file = provider.open(provider.empty('Ledger'))
  let key = 0
  const now = '2026-01-01T00:00:00Z'
  const commands = [
    {
      edit: 'createTable',
      label: 'Ledger',
      fields: [
        { id: 'f_1', kind: 'flag', label: 'Paid', required: false },
        { id: 'f_2', kind: 'duration', label: 'Time', required: false },
      ],
    },
    ...['25:10:00', '24:01:03', '1:00:00'].map((display, i) => ({
      edit: 'addRecord',
      table: 't_1',
      values: [
        { field: 'f_1', display: i === 2 ? 'false' : null },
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
  const bytes = file.save()
  expect(contactTables().readOffice(bytes, 'Ledger.records')).toHaveProperty('refused', 'invalid')
  const opened = provider.open(bytes)
  const read = {
    what: 'object',
    place: 't_1',
    limit: 1,
    role: 'viewer',
    recordGroup: { dimensions: ['f_1'], duration: 'f_2', unit: 'days' },
  } as const
  const subtotal = { field: 'f_1', key: null, count: 2, seconds: 177063, elapsed: '2d 01:11:03' }
  expect(opened.read({ ...read, after: undefined })).toMatchObject({
    next: '1',
    objects: [{ record: { groups: [subtotal], cells: [{ value: null }, { value: 90600, display: '25:10:00' }] } }],
  })
  expect(opened.read({ ...read, after: '1' })).toMatchObject({
    next: '2',
    objects: [{ record: { groups: [subtotal] } }],
  })
  expect(opened.read({ ...read, after: '2' })).toMatchObject({
    objects: [{ record: { groups: [{ key: false, count: 1, seconds: 3600 }] } }],
  })
  expect(opened.save()).toEqual(bytes)
})
