import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('R01 assigns only the first matching color to a projected row without editing the file [cap:RT-34]', () => {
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
  const rules = [
    { color: '#112233', when: { mode: 'all', clauses: [{ field: 'f_1', equals: 'West' }] } },
    { color: '#009988', when: { mode: 'all', clauses: [{ field: 'f_2', equals: 'Pat' }] } },
  ] as const
  const request = { what: 'object', place: 't_1', after: undefined, limit: 1, role: 'viewer' } as const
  const grid = { columns: ['f_2', 'f_1'], frozen: 1 }
  expect(file.read({ ...request, recordGrid: { ...grid, rules } })).toMatchObject({
    objects: [{ id: 'r_2', text: 'Pat\tWest', record: { frozen: 1, highlight: { color: '#112233', priority: 1 } } }],
  })
  expect(file.read({ ...request, recordGrid: { ...grid, rules: [rules[1], rules[0]] } })).toMatchObject({
    objects: [{ record: { highlight: { color: '#009988', priority: 1 } } }],
  })
  expect(file.read({ ...request, recordGrid: { ...grid, columns: ['f_2'], rules } })).toHaveProperty(
    'refused',
    'invalid',
  )
  expect(file.save()).toEqual(prior)
})
