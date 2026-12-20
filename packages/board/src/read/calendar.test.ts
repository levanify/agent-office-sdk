import { isRefusal, type Refusal, type Role, type SessionEvent } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { board, boards, type BoardEdit, type CalendarInput } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const box = { edit: 'addFrame', label: 'Plan', x: 10, y: 20, width: 500, height: 300, clip: true } satisfies BoardEdit
const linked = { kind: 'records', source: 'a_2', table: 't_1', start: 'f_1', end: 'f_2' } satisfies CalendarInput
const tasks = [
  { id: 'r_3', label: 'Ship', start: '2024-03-03', end: '2024-03-03', lane: 1 },
  { id: 'r_2', label: 'Test', start: '2024-03-01', end: '2024-03-02', lane: 2 },
  { id: 'r_1', label: 'Build', start: '2024-02-27', end: '2024-02-28', lane: 0 },
]
const links = [{ from: 'r_2', to: 'r_3', lag: 0 }, { from: 'r_1', to: 'r_2', lag: 1 }]
const local = { kind: 'standalone', tasks, links } satisfies CalendarInput
function example(calendar: CalendarInput) {
  expect(board.listed('setCalendar')?.role).toBe('editor')
  const session = boards.create('Timeline', host())
  value(session.edit([box, { edit: 'setCalendar', id: 'b_1', calendar }]))
  return session
}

test('A02 reopens an embedded schedule and edits only the child with current grants [cap:BO-19]', () => {
  const bytes = value(example(linked).save())
  let allowed = true, writes = 0
  const view = boards.schedule(value(boards.open(bytes, host())), 'b_1', () => 'editor', source => {
    if (source !== 'a_2' || !allowed) return undefined
    return { schedule: (table, start, end) => {
      expect([table, start, end]).toEqual(['t_1', 'f_1', 'f_2'])
      return {
        window: () => [{ id: 'r_21', lane: 0, offset: 0, days: 2 }],
        resize: (revision, id, first, last): SessionEvent => {
          expect([revision, id, first, last]).toEqual([7, 'r_21', '2024-02-28', '2024-02-29'])
          writes++
          return { kind: 'edit', revision: 8, recalculated: 0 }
        },
      }
    } }
  })
  expect(view.window('2024-02-28', '2024-03-01')).toEqual([{ id: 'r_21', lane: 0, offset: 0, days: 2 }])
  expect(view.resize(0, 7, 'r_21', '2024-02-28', '2024-02-29')).toMatchObject({ revision: 8 })
  expect(textOfBytes(bytes)).not.toContain('r_21')
  allowed = false
  expect(view.window('2024-02-28', '2024-03-01')).toMatchObject({ refused: 'not_allowed' })
  expect(view.resize(0, 8, 'r_21', '2024-02-28', '2024-02-29')).toMatchObject({ refused: 'not_allowed' })
  expect(writes).toBe(1)
})

test('A01 reflows standalone successors across leap day in one reversible board revision [cap:BO-19] [cap:BO-19-EXT]', () => {
  const session = example(local)
  const before = session.save()
  const view = boards.schedule(session, 'b_1', () => 'editor')
  expect(view.window('2024-02-28', '2024-03-02')).toEqual([
    { id: 'r_1', lane: 0, offset: 0, days: 1, label: 'Build' }, { id: 'r_2', lane: 2, offset: 2, days: 2, label: 'Test' },
  ])
  expect(view.resize(1, null, 'r_1', '2024-02-27', '2024-03-01')).toMatchObject({ revision: 2 })
  const after = value(session.save())
  const copy = value(boards.open(after, host()))
  expect(boards.schedule(copy, 'b_1', () => 'viewer').window('2024-03-01', '2024-03-05')).toMatchObject([
    { id: 'r_1', offset: 0, days: 1 }, { id: 'r_2', offset: 2, days: 2 }, { id: 'r_3', offset: 4, days: 1 },
  ])
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(after)
})

test('A06 rechecks board authority, ancestor locks, visibility and current revision [cap:BO-19] [cap:BO-19-EXT]', () => {
  const session = example(local)
  let role: Role = 'viewer'
  const view = boards.schedule(session, 'b_1', () => role)
  const resize = () => view.resize(session.revision, null, 'r_1', '2024-02-28', '2024-03-03')
  expect(resize()).toMatchObject({ refused: 'not_allowed' })
  role = 'editor'
  value(session.edit([box, { edit: 'reparentFrame', id: 'b_1', parent: 'b_2' }, { edit: 'lockFrame', id: 'b_2', locked: true }]))
  expect(resize()).toMatchObject({ refused: 'locked' })
  value(session.undo())
  expect(view.resize(1, null, 'r_1', '2024-02-28', '2024-03-03')).toMatchObject({ refused: 'changed_since' })
  value(session.edit([{ edit: 'hideFrame', id: 'b_1', hidden: true }]))
  expect(view.window('2024-02-28', '2024-03-01')).toMatchObject({ refused: 'not_allowed' })
})

test('F03 rejects invalid calendar dates, duplicate tasks, dependency cycles and substituted links [cap:BO-19-EXT]', () => {
  const session = example(local)
  const bytes = value(session.save())
  const first = tasks.at(0)
  if (first === undefined) throw new Error('Expected tasks')
  for (const calendar of [{ ...local, tasks: [...tasks, first] }, { ...local, links: [...links, { from: 'r_3', to: 'r_1', lag: 0 }] }]) {
    expect(session.edit([{ edit: 'setCalendar', id: 'b_1', calendar }])).toMatchObject({ refused: 'invalid' })
  }
  expect(boards.schedule(session, 'b_1', () => 'editor').resize(1, null, 'r_1', '2024-02-30', '2024-03-10')).toMatchObject({ refused: 'invalid' })
  const invalid = textOfBytes(bytes).replace('"to":"r_3"', '"to":"r_9"')
  expect(boards.open(bytesOfText(invalid), host())).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(bytes)
})
