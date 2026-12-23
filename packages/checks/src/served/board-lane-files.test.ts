import { boards, routes, scene } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'

const lane = {
  id: 'b_first',
  parent: null,
  x: 0,
  y: 0,
  width: 140,
  height: 160,
  clip: true,
  label: 'Start',
  locked: false,
}
const second = { ...lane, id: 'b_second', x: 140, label: 'Finish' }
const detail = { ...lane, id: 'b_detail', parent: 'b_second', x: 20, y: 10, width: 50, height: 40, label: 'Detail' }
const target = { ...lane, id: 'b_other', x: 400, label: 'Target' }
const frames = [lane, second, detail, target]
const link = {
  id: 'e_flow',
  from: { id: 'b_detail', side: 'right' },
  to: { id: 'b_other', side: 'left' },
  label: 'Send',
}
const snapshot = { version: 1, title: 'Flow', frames }
const bytes = (data: unknown) => new TextEncoder().encode(JSON.stringify(data))
function value<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw Error(reply.message)
  return reply
}

it('A01 A02 imports a lane pool with a connected card and retains membership and routes after export [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', () => {
  const host = { context: shelfContext }
  const file = value(boards.open(bytes({ ...snapshot, edges: [link] }), host))
  const before = value(file.save())
  expect(value(routes(file.reader))[0]?.points[0]).toEqual({ x: 210, y: 30 })
  const resize = {
    edit: 'resizeLane',
    axis: 'x',
    lanes: ['b_first', 'b_second'],
    index: 0,
    size: 200,
    minimum: 80,
  } as const
  value(file.edit([resize]))
  const data = value(file.save())
  const expected = {
    ...snapshot,
    frames: [{ ...lane, width: 200 }, { ...second, x: 200, width: 80 }, detail, target],
    edges: [link],
  }
  expect(z.json().parse(JSON.parse(new TextDecoder('utf8', { fatal: true }).decode(data)))).toEqual(expected)
  const copy = value(boards.open(data, host))
  expect(scene(copy.reader)[2]).toMatchObject({
    id: 'b_detail',
    parent: 'b_second',
    x: 220,
    y: 10,
    local: { x: 20, y: 10 },
  })
  expect(value(routes(copy.reader))[0]?.points[0]).toEqual({ x: 270, y: 30 })
  value(file.undo())
  expect(value(file.save())).toEqual(before)
  expect(value(copy.save())).toEqual(data)
  value(file.redo())
  expect(value(file.save())).toEqual(data)
  copy.dispose()
  file.dispose()
})

it('T13 requires an explicit Board layout provider for lane edits on an unchanged frame file [cap:BO-03] [cap:CMD-BOARD-RESIZE-LANE]', () => {
  const data = bytes(snapshot)
  const edit = { edit: 'resizeLane', axis: 'x', lanes: ['b_first', 'b_second'], index: 0, size: 200, minimum: 80 }
  const settle = { now: '2026-01-01T00:00:00Z', fresh: 'no' } as const
  const basic = boardFrames().open(data)
  const before = basic.save()
  expect(basic.request([edit], shelfContext(), settle)).toHaveProperty('refusal')
  expect(basic.save()).toEqual(before)
  const service = boardFrames({ layout: true })
  expect(service.edits.find((e) => e.name === 'resizeLane')?.role).toBe('editor')
  const open = service.open(data)
  expect(open.request([edit], shelfContext(), settle)).not.toHaveProperty('refusal')
  const stored = service.open(open.save())
  expect(stored.read({ what: 'object', place: detail.id, role: 'viewer', after: undefined, limit: 1 })).toMatchObject({
    objects: [{ id: detail.id, frame: { x: 220, y: 10, parent: second.id, local: { x: 20, y: 10 } } }],
  })
  expect(basic.save()).toEqual(before)
})
