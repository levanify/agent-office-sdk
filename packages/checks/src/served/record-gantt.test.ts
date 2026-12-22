import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('F09 numbers every Gantt task before paging and previews only changed dates [cap:RT-24]', () => {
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
  const prior = file.save()
  const request = { what: 'object', place: 't_1', after: undefined, limit: 1, role: 'editor' } as const
  const grid = { columns: ['f_1', 'f_2'], frozen: 0 }
  const schedule = { start: 'f_1', end: 'f_2', from: '2024-02-29', through: '2024-03-02', timezone: 'America/New_York' }

  const resize = { record: 'r_2', start: '2024-02-28', end: '2024-03-02' }
  const recordGrid = { ...grid, schedule: { ...schedule, mode: 'gantt', scale: 'week', resize } } as const
  expect(file.read({ ...request, recordGrid })).toMatchObject({
    next: '1',
    objects: [{ id: 'r_2' }],
    recordSchedule: {
      total: 3,
      lanes: 3,
      days: 3,
      entries: [{ id: 'r_2', offset: 0, days: 2, lane: 0 }],
      edits: [{ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_2', display: '2024-03-02' }],
    },
  })
  expect(file.read({ ...request, recordGrid, after: '2' })).toMatchObject({
    objects: [{ id: 'r_4' }],
    recordSchedule: { entries: [{ id: 'r_4', offset: 2, days: 1, lane: 2 }] },
  })
  expect(file.read({ ...request, recordGrid, role: 'viewer' })).toHaveProperty('refused', 'not_allowed')
  expect(file.save()).toEqual(prior)
})
