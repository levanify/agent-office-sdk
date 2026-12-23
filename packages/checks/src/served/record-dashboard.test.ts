import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('F09 derives the chart and metric from all rows in a filtered record view [cap:RT-35] [cap:RT-36] [cap:RT-37]', () => {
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
    recordGrid: { columns: ['f_1', 'f_2'], frozen: 0, dashboard: { widgets: ['bars', 'metric'] } },
    recordFilter: { mode: 'all', clauses: [{ field: 'f_1', equals: null }] },
    place: 't_1',
    limit: 1,
    role: 'viewer',
    recordGroup: { dimensions: ['f_1'], duration: 'f_2', unit: 'days' },
  } as const
  const metric = { count: 2, seconds: 177063, elapsed: '2d 01:11:03' }
  const expected = {
    widgets: [
      { kind: 'bars', total: 1, offset: 0, items: [{ ...metric, path: [{ field: 'f_1', key: null }] }] },
      { kind: 'metric', ...metric },
    ],
  }
  const first = opened.read({ ...read, after: undefined })
  expect(first).toMatchObject({ next: '1', recordDashboard: expected })
  expect(opened.read({ ...read, after: '1' })).toMatchObject({ recordDashboard: expected })
  expect(
    opened.read({
      ...read,
      after: undefined,
      recordFilter: { mode: 'all', clauses: [{ field: 'f_1', equals: false }] },
    }),
  ).toMatchObject({
    recordDashboard: {
      widgets: [
        {
          kind: 'bars',
          total: 1,
          offset: 0,
          items: [{ path: [{ field: 'f_1', key: false }], count: 1, seconds: 3600 }],
        },
        { kind: 'metric', count: 1, seconds: 3600 },
      ],
    },
  })
  expect(opened.save()).toEqual(bytes)
})
