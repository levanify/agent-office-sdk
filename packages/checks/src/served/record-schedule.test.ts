import { contactTables } from '@office/server'
import { expect, it } from 'vitest'

it('F09 clips calendar spans and computes the local drop date on each side of daylight saving [cap:RT-21] [cap:RT-27]', () => {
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
  for (const [utc, start, end] of [
    ['2024-03-10T04:30:00Z', '2024-03-09', '2024-03-11'],
    ['2024-03-11T04:30:00Z', '2024-03-11', '2024-03-13'],
  ] as const) {
    const result = file.read({
      ...request,
      recordGrid: { ...grid, schedule: { ...schedule, mode: 'calendar', move: { record: 'r_2', utc } } },
    })
    expect(result).toMatchObject({
      next: '1',
      objects: [{ id: 'r_2' }],
      recordSchedule: {
        total: 3,
        lanes: 2,
        days: 3,
        entries: [{ id: 'r_2', start: '2024-02-28', end: '2024-03-01', offset: 0, lane: 0, days: 2 }],
        edits: [
          { edit: 'setField', record: 'r_2', field: 'f_1', display: start },
          { edit: 'setField', record: 'r_2', field: 'f_2', display: end },
        ],
      },
    })
  }
  expect(
    file.read({ ...request, after: '1', recordGrid: { ...grid, schedule: { ...schedule, mode: 'timeline' } } }),
  ).toMatchObject({
    next: '2',
    objects: [{ id: 'r_3' }],
    recordSchedule: { entries: [{ id: 'r_3', offset: 0, lane: 1, days: 2 }] },
  })
  expect(file.save()).toEqual(prior)
})
