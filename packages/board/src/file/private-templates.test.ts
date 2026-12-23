import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { boards, scene, type BoardEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
function host(start = 0) {
  let id = start
  return {
    context: () => ({
      ids: { next: () => String(++id) },
      author: 'u_1',
      now: '2026-04-01T00:00:00Z',
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const frame = {
  edit: 'addFrame',
  label: 'Roadmap',
  x: 10,
  y: 20,
  width: 300,
  height: 200,
  clip: true,
} satisfies BoardEdit
const entry = { key: 'release', title: 'Planning', tags: ['Seasonal'] }

test('A02 A07 detaches live tables, calendars and sheet ranges before duplicating or publishing a Board [cap:BO-07] [cap:BO-07-EXT]', () => {
  const original = boards.create('Private', host())
  value(
    original.edit([
      frame,
      frame,
      frame,
      frame,
      {
        edit: 'bindRecords',
        id: 'b_1',
        binding: { source: 'a_private', table: 't_1', group: 'f_1', order: 'f_2', measure: null, fields: ['f_1'] },
      },
      { edit: 'bindSheet', id: 'b_2', sheet: { source: 'a_private', range: 'totals' } },
      {
        edit: 'setCalendar',
        id: 'b_3',
        calendar: { kind: 'records', source: 'a_private', table: 't_1', start: 'f_1', end: 'f_2' },
      },
      {
        edit: 'setCalendar',
        id: 'b_4',
        calendar: {
          kind: 'standalone',
          tasks: [{ id: 'r_1', label: 'Local task', start: '2026-07-01', end: '2026-07-02', lane: 0 }],
          links: [],
        },
      },
      { edit: 'lockFrame', id: 'b_1', locked: true },
    ]),
  )
  const before = value(original.save())
  expect(new TextDecoder().decode(before).split('a_private')).toHaveLength(4)
  const library = boards.library()
  value(library.publish(entry, before))
  const saved = value(library.instantiate(entry.key, 'Public', host(20)))
  const copy = value(boards.duplicate(before, 'Copy', host(30)))
  for (const session of [saved, copy]) {
    const bytes = value(session.save())
    const detached = value(boards.open(bytes, host(40)))
    expect(scene(detached.reader)).toHaveLength(4)
    expect(scene(detached.reader)[0]?.locked).toBe(true)
    expect(new TextDecoder().decode(bytes)).toContain('Local task')
    expect(new TextDecoder().decode(bytes)).not.toContain('a_private')
  }
  expect(value(original.save())).toEqual(before)
  const linked = value(boards.open(before, host(80)))
  value(linked.edit([{ edit: 'bindSheet', id: 'b_2', sheet: { source: 'a_different', range: 'totals' } }]))
  expect(library.publish(entry, value(linked.save()))).toEqual(entry)
})

test('A02 A07 keeps one library entry immutable across publication, search and key retries [cap:BO-07-EXT]', () => {
  const library = boards.library(),
    bytes = value(boards.create('Plan', host()).save())
  const published = value(library.publish(entry, bytes))
  const [match] = library.search('SEASONAL')
  if (!match) throw Error('Missing entry')
  for (const item of [published, match]) {
    Reflect.set(item, 'title', 'Changed')
    Reflect.set(item.tags, '0', 'Changed')
  }
  expect(library.search('plan')).toEqual([entry])
  expect(library.search('seasonal')).toEqual([entry])
  expect(library.publish(entry, bytes)).toEqual(entry)
  expect(library.publish({ ...entry, tags: ['Other'] }, bytes)).toMatchObject({ refused: 'changed_since' })
})
