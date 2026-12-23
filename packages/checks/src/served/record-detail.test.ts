import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('R01 opens only the ordered fields of a versioned detail panel [cap:RT-39] [cap:RT-39-EXT]', () => {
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
    {
      edit: 'addRecord',
      table: 't_1',
      values: [
        { field: 'f_1', display: 'West' },
        { field: 'f_2', display: 'Pat' },
        { field: 'f_3', display: 'Omit' },
      ],
    },
  ]
  expect(
    file.request(
      commands,
      { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
      { now, fresh: 'no' },
    ),
  ).toHaveProperty('edits')
  const prior = file.save()
  const detail = {
    version: 1,
    sections: [
      { label: 'Person', fields: ['f_2'] },
      { label: 'Area', fields: ['f_1'] },
    ],
  } as const
  const request = {
    what: 'object',
    place: 't_1/r_2',
    after: undefined,
    limit: 1,
    role: 'viewer',
    recordGrid: { columns: ['f_3', 'f_1'], frozen: 1, detail },
  } as const
  const read = file.read(request)
  expect(read).toMatchObject({
    objects: [
      {
        id: 'r_2',
        text: 'Pat\tWest',
        record: {
          detail,
          cells: [
            { field: 'f_2', display: 'Pat' },
            { field: 'f_1', display: 'West' },
          ],
        },
      },
    ],
  })
  expect(JSON.stringify(read)).not.toContain('Omit')
  expect(file.read({ ...request, recordGrid: { columns: ['f_1', 'f_3'], frozen: 0 } })).toMatchObject({
    objects: [{ text: 'West\tOmit' }],
  })
  expect(file.read({ ...request, place: 't_1' })).toHaveProperty('refused', 'invalid')
  expect(file.save()).toEqual(prior)
})
