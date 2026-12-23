import { boards, frameInWorld } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'

const root = {
  id: 'b_start',
  x: 0,
  y: 0,
  width: 20,
  height: 20,
  label: 'Start',
  clip: false,
  locked: false,
  parent: null,
}
const box = { ...root, id: 'b_member', parent: 'b_start', x: 10, width: 10, height: 50, label: 'Member' }
const middle = { ...root, id: 'b_middle', x: 90, y: 60, label: 'Middle' }
const end = { ...root, id: 'b_end', x: 200, y: 80, label: 'End' }
const sample = { version: 1, title: 'Arrange', frames: [root, box, middle, end] }
const style = {
  preset: 'rect',
  fill: '#336699',
  colour: '#ffffff',
  size: 8,
  bold: false,
  italic: false,
  degrees: 90,
} as const
const turn = { edit: 'styleFrame', id: box.id, ...style } as const
const space = { edit: 'arrangeFrames', ids: [end.id, root.id, middle.id], axis: 'x', mode: 'distribute' } as const
const input = () => new TextEncoder().encode(JSON.stringify(sample))
const host = { context: shelfContext }
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}

it('A01 A02 opens a group snapshot and exports exact local offsets and equal gaps around a rotated member [cap:BO-04] [cap:CMD-BOARD-ARRANGE-FRAMES] [cap:CMD-BOARD-STYLE-FRAME]', () => {
  const file = value(boards.open(input(), host))
  const before = value(file.save())
  value(file.edit([turn, space]))
  const saved = value(file.save())
  const expected = { ...sample, frames: [root, { ...box, style }, { ...middle, x: 110 }, end] }
  expect(z.json().parse(JSON.parse(new TextDecoder('utf8', { fatal: true }).decode(saved)))).toEqual(expected)
  const copy = value(boards.open(saved, host))
  if (copy.reader === undefined) throw Error('Missing reopened Board')
  expect(frameInWorld(copy.reader, box.id)).toMatchObject({
    style,
    local: { x: 10, y: 0 },
    paint: { left: -10, right: 40, top: 20, bottom: 30 },
  })
  value(file.undo())
  expect(value(file.save())).toEqual(before)
  expect(value(copy.save())).toEqual(saved)
  value(file.redo())
  expect(value(file.save())).toEqual(saved)
  file.dispose()
  copy.dispose()
})

it('T13 keeps Board style and arrangement permissions independent on provider requests [cap:BO-04] [cap:CMD-BOARD-ARRANGE-FRAMES] [cap:CMD-BOARD-STYLE-FRAME]', () => {
  const settle = { now: '2026-01-01T00:00:00Z', fresh: 'no' } as const
  const styled = boardFrames({ layout: true, allow: (name) => name === 'styleFrame' })
  const aligned = boardFrames({ layout: true, allow: (name) => name === 'arrangeFrames' })
  const one = styled.open(input()),
    two = aligned.open(input())
  const before = one.save()
  expect(one.request([space], shelfContext(), settle)).toHaveProperty('refusal')
  expect(two.request([turn], shelfContext(), settle)).toHaveProperty('refusal')
  expect(one.save()).toEqual(before)
  expect(two.save()).toEqual(before)
  expect(one.request([turn], shelfContext(), settle)).not.toHaveProperty('refusal')
  expect(two.request([space], shelfContext(), settle)).not.toHaveProperty('refusal')
  expect(() => boardFrames().open(one.save())).toThrow()
  expect(() => aligned.open(one.save())).toThrow()
  expect(styled.open(one.save()).save()).toEqual(one.save())
})
