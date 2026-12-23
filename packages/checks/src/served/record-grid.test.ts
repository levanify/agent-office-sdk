import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('T01 projects an ordered page without exposing hidden columns in its summary [cap:RT-19] [cap:RT-32]', () => {
  const provider = contactTables()
  const file = provider.open(provider.empty('Archive'))
  let key = 0
  const now = '2026-01-01T00:00:00Z'
  const commands = [
    {
      edit: 'createTable',
      label: 'Names',
      fields: ['Region', 'Name', 'Notes'].map((label, i) => ({
        id: 'f_' + String(i + 1),
        kind: 'text',
        label,
        required: true,
      })),
    },
    ...['West', 'East', 'East', 'East'].map((region, i) => ({
      edit: 'addRecord',
      table: 't_1',
      values: [
        { field: 'f_1', display: region },
        { field: 'f_2', display: i === 2 ? 'Zed' : 'Pat' },
        { field: 'f_3', display: 'Omit' },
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
  const request = {
    what: 'object',
    place: 't_1',
    after: undefined,
    limit: 2,
    role: 'viewer',
    recordOrder: [
      { field: 'f_1', direction: 'asc' },
      { field: 'f_2', direction: 'desc' },
    ],
    recordGrid: { columns: ['f_2', 'f_1'], frozen: 1 },
  } as const
  const first = file.read(request)
  expect(first).toMatchObject({
    next: '2',
    objects: [
      {
        id: 'r_4',
        text: 'Zed\tEast',
        record: {
          frozen: 1,
          cells: [
            { field: 'f_2', display: 'Zed' },
            { field: 'f_1', display: 'East' },
          ],
        },
      },
      { id: 'r_3', text: 'Pat\tEast' },
    ],
  })
  expect(file.read({ ...request, after: '2' })).toMatchObject({
    objects: [
      { id: 'r_5', text: 'Pat\tEast' },
      { id: 'r_2', text: 'Pat\tWest' },
    ],
  })
  expect(file.save()).toEqual(prior)
})
