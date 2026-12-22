import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('A01 refuses a card move beyond the edit limit without partial renumbering [cap:RT-20]', () => {
  const provider = contactTables({ scalarFields: true })
  const file = provider.open(provider.empty('Queue'))
  let key = 0
  const now = '2026-01-01T00:00:00Z'
  const commands = [
    {
      edit: 'createTable',
      label: 'Tasks',
      fields: [
        {
          id: 'f_1',
          label: 'Stage',
          kind: 'choice',
          required: false,
          multiple: false,
          options: [
            { id: 'o_1', label: 'New' },
            { id: 'o_2', label: 'Done' },
          ],
        },
        { id: 'f_2', label: 'Rank', kind: 'decimal', precision: 0, unit: '', required: true },
      ],
    },
    ...Array.from({ length: 999 }, (_, i) => ({
      edit: 'addRecord',
      table: 't_1',
      values: [
        { field: 'f_1', display: i === 0 ? 'o_1' : 'o_2' },
        { field: 'f_2', display: '0' },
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
    role: 'editor',
    recordGrid: {
      columns: ['f_1', 'f_2'],
      frozen: 0,
      kanban: { group: 'f_1', rank: 'f_2', move: { record: 'r_2', destination: 'o_2', position: 1 } },
    },
  } as const

  const projected = file.read(request)
  expect(projected).toHaveProperty('recordBoard.edits.length', 1000)
  expect(file.save()).toEqual(prior)
  expect(
    file.request(
      [
        {
          edit: 'addRecord',
          table: 't_1',
          values: [
            { field: 'f_1', display: 'o_2' },
            { field: 'f_2', display: '0' },
          ],
        },
      ],
      { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
      { now, fresh: 'no' },
    ),
  ).toHaveProperty('edits')
  const after = file.save()
  expect(file.read(request)).toHaveProperty('refused', 'invalid')
  expect(file.save()).toEqual(after)
})
