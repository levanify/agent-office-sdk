import type { RawEdit } from '@office/core'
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

  const update = (command: RawEdit) =>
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

it('A01 refuses a pending baseline when another session changed the dates before acceptance [cap:RT-26] [cap:CMD-RECORDS-FREEZE-BASELINE]', () => {
  const provider = contactTables({ scalarFields: true })
  const fields = [
    { id: 'f_1', label: 'Start', kind: 'date', required: false },
    { id: 'f_2', label: 'Finish', kind: 'date', required: false },
  ]
  const rows = ['r_1', 'r_2'].map((id) => ({ id, values: fields.map((f) => ({ field: f.id, display: '2025-01-01' })) }))
  const data = new TextEncoder().encode(
    JSON.stringify({
      version: 1,
      title: 'Office',
      tables: [{ definition: { id: 't_1', label: 'Team', fields }, rows }],
    }),
  )
  const pending = provider.open(data)
  const changed = provider.open(data)
  const now = '2026-01-01T00:00:00Z'
  const context = { author: 'u_1', ids: { next: () => '7' }, now, linked: () => undefined, upload: () => undefined }
  const settle = { now, fresh: 'no' } as const
  const capture = pending.request([{ edit: 'freezeBaseline', table: 't_1', start: 'f_1', end: 'f_2' }], context, settle)
  expect(capture).toHaveProperty('edits')
  if ('refusal' in capture) throw Error(capture.refusal.message)
  expect(
    changed.request(
      [{ edit: 'setField', table: 't_1', record: 'r_1', field: 'f_2', display: '2025-01-02' }],
      context,
      settle,
    ),
  ).toHaveProperty('edits')
  const before = changed.save()
  expect(changed.accept(capture.edits, settle)).toMatchObject({ index: 0, refusal: { refused: 'changed_since' } })
  expect(changed.save()).toEqual(before)
  const same = provider.open(data)
  expect(same.accept(capture.edits, settle)).toHaveProperty('edits')
  expect(same.save()).toEqual(pending.save())
})

it('A09 refuses to import or erase a date required by a task constraint [cap:RT-25] [cap:CMD-RECORDS-SET-DEPENDENCIES]', () => {
  const provider = contactTables({ scalarFields: true })
  const fields = [
    { id: 'f_1', label: 'Start', kind: 'date', required: false },
    { id: 'f_2', label: 'Finish', kind: 'date', required: false },
  ]
  const dates = { start: 'f_1', end: 'f_2' }
  const planning = { ...dates, links: [{ kind: 'finishToStart', from: 'r_1', to: 'r_2', lag: 0 }] }
  const data = (date: string | null) =>
    new TextEncoder().encode(
      JSON.stringify({
        version: 1,
        title: 'Office',
        tables: [
          {
            definition: { id: 't_1', label: 'Team', fields },
            planning,
            rows: ['r_1', 'r_2'].map((id) => ({
              id,
              values: fields.map((f) => ({ field: f.id, display: id === 'r_2' ? date : '2025-01-01' })),
            })),
          },
        ],
      }),
    )
  expect(provider.readOffice(data(null), 'Schedule.records')).toHaveProperty('refused', 'invalid')
  expect(provider.readOffice(data('2025-01-02'), 'Schedule.records')).toHaveProperty('snapshot')
  const file = provider.open(data('2025-01-02'))
  const now = '2026-01-01T00:00:00Z'
  const context = { author: 'u_1', ids: { next: () => '7' }, now, linked: () => undefined, upload: () => undefined }
  const settle = { now, fresh: 'no' } as const
  const clear = { edit: 'setField', table: 't_1', record: 'r_2', field: 'f_2', display: null }
  expect(file.request([clear], context, settle)).toMatchObject({ index: 0, refusal: { refused: 'invalid' } })
  expect(
    file.request([{ edit: 'setDependencies', table: 't_1', ...dates, links: [] }, clear], context, settle),
  ).toHaveProperty('edits')
})
