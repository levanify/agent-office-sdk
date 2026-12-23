import { boards, routes, type BoardEdit } from '@office/board'
import { isRefusal, placeFrom, type Refusal } from '@office/core'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const now = '2026-12-19T00:00:00Z'
function host() {
  let next = 0
  return {
    context: () => ({
      now,
      author: 'u_1',
      ids: { next: () => String(++next) },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const box = { edit: 'addFrame', x: 0, y: 0, label: 'From', width: 50, height: 40, clip: false } satisfies BoardEdit
const target = { ...box, x: 250, label: 'To' }
const third = { ...box, x: 110, y: 120, label: 'Other' }
const connect = {
  edit: 'connectFrames',
  label: 'Review',
  from: { id: 'b_1', side: 'right' },
  to: { id: 'b_2', side: 'left' },
} satisfies BoardEdit
const reconnect = {
  edit: 'reconnectFrames',
  id: 'e_4',
  from: connect.from,
  to: { id: 'b_3', side: 'left' },
} satisfies BoardEdit
const settle = { now, fresh: 'no' } as const
const ask = { what: 'object', place: undefined, after: undefined, limit: 10, role: 'viewer' } as const
it('T13 A01 reads connected ports on an announced Board and reroutes after moving an endpoint [cap:BO-12] [cap:CMD-BOARD-CONNECT-FRAMES] [cap:CMD-BOARD-RECONNECT-FRAMES]', () => {
  const basic = boardFrames({ layout: true })
  const names = ['connectFrames', 'reconnectFrames']
  expect(basic.edits.some((e) => names.includes(e.name))).toBe(false)
  const provider = boardFrames({ layout: true, allow: (name) => names.includes(name) })
  expect(
    provider.edits
      .filter((e) => names.includes(e.name))
      .map((e) => e.name)
      .sort(),
  ).toEqual(names)
  const file = provider.open(provider.empty('Flow'))
  const context = host().context()
  expect(file.request([box, target, third, connect], context, settle)).not.toHaveProperty('refusal')
  const before = file.snapshotFor('viewer')
  const mark = () => file.marks()(placeFrom('e_4'))
  expect(mark()).toBeDefined()
  expect(() => basic.open(before)).toThrow()
  expect(file.read({ ...ask, what: 'outline', after: '3' })).toMatchObject({
    outline: [{ id: 'e_4', title: 'Review' }],
  })
  const edge = { from: connect.from, to: connect.to }
  const camera = { center: { x: 120, y: 20 }, width: 20, height: 10, zoom: 1 }
  const region = () => file.read({ ...ask, place: 'board.viewport:' + JSON.stringify(camera) })
  expect(region()).toMatchObject({ objects: [{ id: 'e_4', kind: 'connector', edge }] })
  const read = () => value(file.read({ ...ask, place: 'e_4' })).objects?.[0]
  const path = () => value(routes(value(boards.open(file.snapshotFor('viewer'), host())).reader))[0]?.points
  const first = path()
  expect(first?.at(-1)).toEqual({ x: 250, y: 20 })
  expect(read()).toMatchObject({ id: 'e_4', edge: { ...edge, route: { points: first } } })
  expect(file.request([{ edit: 'moveFrame', id: 'b_2', x: 300, y: 80 }], context, settle)).not.toHaveProperty('refusal')
  expect(path()?.at(-1)).toEqual({ x: 300, y: 100 })
  expect(read()).toMatchObject({ id: 'e_4', edge: { ...edge, route: { points: path() } } })
  const prior = mark()
  expect(file.request([reconnect], context, settle)).not.toHaveProperty('refusal')
  expect(mark()).not.toEqual(prior)
  expect(path()?.at(-1)).toEqual({ x: 110, y: 140 })
  const saved = provider.open(file.snapshotFor('viewer'))
  expect(saved.read({ ...ask, place: 'e_4' })).toMatchObject({
    objects: [{ id: 'e_4', text: 'Review', edge: { from: connect.from, to: reconnect.to, route: { points: path() } } }],
  })
  expect(saved.read({ ...ask, place: 'e_missing' })).toMatchObject({ refused: 'deleted' })
})
it('A08 refuses to detach a locked original endpoint during reconnection and rolls back the entire request [cap:BO-12] [cap:CMD-BOARD-RECONNECT-FRAMES]', () => {
  const file = boards.create('Review', host())
  value(file.edit([box, target, third, connect]))
  const before = file.save()
  expect(file.edit([{ edit: 'lockFrame', id: 'b_2', locked: true }, reconnect])).toMatchObject({ refused: 'locked' })
  expect(file.save()).toEqual(before)
  value(file.edit([reconnect]))
  value(file.undo())
  expect(file.save()).toEqual(before)
})
