import { shelfContext } from '@office/draw'
import { boardFrames } from '@office/server'
import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'

const ask = { role: 'viewer', what: 'object', place: undefined, after: undefined, limit: 10 } as const
const tasks = [
  { id: 'r_1', label: 'Brief', start: '2024-02-27', end: '2024-02-28', lane: 1 },
  { id: 'r_2', label: 'Draft', start: '2024-02-29', end: '2024-03-01', lane: 2 },
  { id: 'r_3', label: 'Review', start: '2024-03-03', end: '2024-03-03', lane: 0 },
]
const links = [
  { from: 'r_1', to: 'r_2', lag: 0 },
  { from: 'r_2', to: 'r_3', lag: 1 },
]
it('A02 T13 announces Board calendars, reflows a leap-day dependency chain and preserves atomic date edits [cap:BO-19] [cap:BO-19-EXT] [cap:CMD-BOARD-SET-CALENDAR]', () => {
  const provider = boardFrames({ layout: true, allow: (name) => name === 'setCalendar' })
  expect(boardFrames({ layout: true }).edits.some((e) => e.name === 'setCalendar')).toBe(false)
  const file = provider.open(provider.empty('Plan'))
  const context = shelfContext(),
    settle = { now: context.now, fresh: 'no' } as const
  expect(
    file.request(
      [{ edit: 'addFrame', label: 'Tasks', width: 620, height: 360, x: 0, y: 0, clip: true }],
      context,
      settle,
    ),
  ).not.toHaveProperty('refusal')
  const read = file.read(ask)
  if (isRefusal(read)) throw Error(read.message)
  const id = read.objects?.[0]?.id
  if (id === undefined) throw Error('Missing frame')
  const set = (calendar: unknown) => ({ edit: 'setCalendar', id, calendar })
  const plan = { kind: 'standalone', tasks, links }
  expect(file.request([set(plan)], context, settle)).not.toHaveProperty('refusal')
  const saved = file.snapshotFor('viewer')
  expect(() => boardFrames({ layout: true }).open(saved)).toThrow()
  const opened = provider.open(saved)
  const readPlan = () => opened.read({ ...ask, place: id })
  expect(readPlan()).toMatchObject({ objects: [{ frame: { calendar: plan } }] })
  const resize = { kind: 'resize', id: 'r_1', start: '2024-02-29', end: '2024-03-01' }
  for (const calendar of [
    { ...plan, links: [...links, { from: 'r_3', to: 'r_1', lag: 0 }] },
    { ...resize, id: 'r_4' },
    { ...resize, start: '2024-02-30' },
    { ...resize, end: '9999-12-31' },
    { ...resize, id: 'r_2', start: '2024-02-28' },
  ]) {
    expect(opened.request([set(calendar)], context, settle)).toHaveProperty('refusal')
    expect(opened.snapshotFor('viewer')).toEqual(saved)
  }
  expect(opened.request([set(resize)], context, settle)).not.toHaveProperty('refusal')
  expect(readPlan()).toMatchObject({
    objects: [
      {
        frame: {
          calendar: {
            kind: 'standalone',
            links,
            tasks: [
              { id: 'r_1', start: '2024-02-29', end: '2024-03-01' },
              { id: 'r_2', start: '2024-03-02', end: '2024-03-03' },
              { id: 'r_3', start: '2024-03-05', end: '2024-03-05' },
            ],
          },
        },
      },
    ],
  })
})
