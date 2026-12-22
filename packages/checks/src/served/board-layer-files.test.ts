import { boards, present, scene } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('A01 A02 reopens an independent layer file and keeps suppressed descendants out of presentation only [cap:BO-05] [cap:CMD-BOARD-STACK-FRAME] [cap:CMD-BOARD-HIDE-FRAME]', () => {
  const base = {
    id: 'b_base',
    x: 0,
    y: 0,
    width: 200,
    height: 100,
    label: 'Base',
    clip: true,
    locked: false,
    parent: null,
  }
  const group = { ...base, id: 'b_group', label: 'Group' }
  const child = { ...base, id: 'b_child', parent: group.id, x: 20, y: 10, width: 80, height: 40, label: 'Child' }
  const sample = { version: 1, title: 'Order', frames: [base, group, child] }
  const bytes = new TextEncoder().encode(JSON.stringify(sample))
  const host = { context: shelfContext }
  const file = value(boards.open(bytes, host))
  const original = value(file.save())
  value(
    file.edit([
      { edit: 'stackFrame', id: base.id, relativeTo: group.id, position: 'above' },
      { edit: 'hideFrame', id: group.id, hidden: true },
    ]),
  )
  const stored = value(file.save())
  expect(z.json().parse(JSON.parse(new TextDecoder('utf8', { fatal: true }).decode(stored)))).toEqual({
    ...sample,
    frames: [{ ...group, hidden: true }, base, child],
  })
  const copy = value(boards.open(stored, host))
  const show = value(present(copy, [group.id, base.id], { width: 800, height: 600 }, false))
  expect(show.audience()).toMatchObject({ frame: base.id, items: [] })
  expect(scene(copy.reader).map((o) => o.id)).toEqual([group.id, child.id, base.id])
  value(file.undo())
  expect(value(file.save())).toEqual(original)
  expect(value(copy.save())).toEqual(stored)
  value(file.redo())
  expect(value(file.save())).toEqual(stored)
  expect(() => boardFrames().open(stored)).toThrow()
  expect(boardFrames({ layout: true }).open(stored).save()).toEqual(stored)
  const deny = boardFrames({ layout: true, allow: (name) => name === 'stackFrame' }).open(original)
  expect(
    deny.request([{ edit: 'hideFrame', id: group.id, hidden: true }], shelfContext(), {
      now: '2026-01-01T00:00:00Z',
      fresh: 'no',
    }),
  ).toHaveProperty('refusal')
  expect(deny.save()).toEqual(original)
  file.dispose()
  copy.dispose()
})
