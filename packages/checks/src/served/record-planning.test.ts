import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

function project() {
  const provider = contactTables({ scalarFields: true })
  const file = provider.open(provider.empty('Schedule'))
  let key = 0
  const now = '2026-01-01T00:00:00Z'
  const span = (start: string, end: string) => ({
    edit: 'addRecord',
    table: 't_1',
    values: [
      { field: 'f_1', display: start },
      { field: 'f_2', display: end },
    ],
  })
  expect(
    file.request(
      [
        {
          edit: 'createTable',
          label: 'Tasks',
          fields: [
            { id: 'f_1', kind: 'date', label: 'Start', required: true },
            { id: 'f_2', kind: 'date', label: 'End', required: true },
          ],
        },
        span('2024-02-28', '2024-03-01'),
        span('2024-02-29', '2024-03-01'),
        span('2024-03-02', '2024-03-02'),
      ],
      { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
      { now, fresh: 'no' },
    ),
  ).toHaveProperty('edits')

  const update = (command: Record<string, unknown>) =>
    file.request(
      [command],
      { author: 'u_1', ids: { next: () => String(++key) }, now, linked: () => undefined, upload: () => undefined },
      { now, fresh: 'no' },
    )
  const fields = { table: 't_1', start: 'f_1', end: 'f_2' }
  const read = {
    what: 'object',
    place: 't_1',
    after: undefined,
    limit: 3,
    role: 'editor',
    recordGrid: {
      columns: ['f_1', 'f_2'],
      frozen: 0,
      schedule: {
        start: 'f_1',
        end: 'f_2',
        mode: 'gantt',
        scale: 'day',
        from: '2024-02-28',
        through: '2024-03-12',
        timezone: 'UTC',
      },
    },
  } as const
  return { file, update, read, fields, provider }
}
it('A01 saves task links, previews successors and identifies a rejected cyclic edit [cap:RT-25] [cap:CMD-RECORDS-SET-DEPENDENCIES]', () => {
  const { file, update, read, fields, provider } = project()
  const links = [
    { kind: 'finishToStart', from: 'r_2', to: 'r_3', lag: 1 },
    { kind: 'finishToStart', from: 'r_3', to: 'r_4', lag: 0 },
  ]
  expect(update({ edit: 'setDependencies', ...fields, links })).toHaveProperty('edits')
  const copy = provider.open(file.save())
  expect(copy.read(read)).toMatchObject({
    recordSchedule: {
      links,
      entries: [
        { id: 'r_2' },
        { id: 'r_3', start: '2024-02-29', proposal: { start: '2024-03-03', end: '2024-03-04' } },
        { id: 'r_4', proposal: { start: '2024-03-05', end: '2024-03-05' } },
      ],
    },
  })
  expect(
    update({
      edit: 'setDependencies',
      ...fields,
      links: [...links, { kind: 'finishToStart', from: 'r_4', to: 'r_2', lag: 0 }],
    }),
  ).toMatchObject({ index: 0, refusal: { refused: 'invalid' } })
  expect(file.save()).toEqual(copy.save())
})
it('A01 reopens task drift and identifies the rejected attempt to replace original dates [cap:RT-26] [cap:CMD-RECORDS-FREEZE-BASELINE]', () => {
  const { file, update, read, fields, provider } = project()
  const capture = { edit: 'freezeBaseline', ...fields }
  expect(update(capture)).toHaveProperty('edits')
  expect(update({ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_2', display: '2024-03-04' })).toHaveProperty(
    'edits',
  )
  expect(update(capture)).toMatchObject({ index: 0, refusal: { refused: 'invalid' } })
  expect(provider.open(file.save()).read(read)).toMatchObject({
    recordSchedule: {
      baseline: 'b_5',
      entries: [
        { id: 'r_2', baseline: { start: '2024-02-28', end: '2024-03-01', startDays: 0, endDays: 3 } },
        { id: 'r_3', baseline: { startDays: 0, endDays: 0 } },
        { id: 'r_4', baseline: { startDays: 0, endDays: 0 } },
      ],
    },
  })
})
