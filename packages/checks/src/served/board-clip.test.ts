import { boardPowerPoint } from '@office/board'
import { isRefusal } from '@office/core'
import { readDeck, shapesOn } from '@office/deck'
import { boardFrames, registryOf, Workbench } from '@office/server'
import { expect, it } from 'vitest'

const root = {
  id: 'b_1',
  x: 0,
  y: 0,
  width: 400,
  height: 200,
  label: 'Section',
  clip: true,
  locked: false,
  parent: null,
}
const nested = { ...root, id: 'b_2', parent: 'b_1', x: 20, y: 20, width: 220, height: 140, label: 'Nested' }
const step = { ...nested, id: 'b_3', parent: 'b_2', x: 15, width: 80, height: 50, label: 'Child' }
async function project(frames: readonly unknown[]) {
  const title = 'Plan',
    snapshot = new TextEncoder().encode(JSON.stringify({ version: 1, title, frames }))
  const work = new Workbench(registryOf([boardFrames({ layout: true })]), undefined, (error) => {
    throw error
  })
  const of = { title, snapshot, name: 'test', from: 0, revision: 0, type: 'board', changes: [] }
  const ask = boardPowerPoint({ frames: ['b_1'], scale: 1 })
  if (isRefusal(ask)) throw Error(ask.message)
  return work.carryOut({ name: 'write', takes: { of, how: { copy: 'full', ...ask } } })
}
it('A02 retains nested Board groups and sibling order beside fully clipped faces in a reopened deck [cap:BO-49]', async () => {
  const reply = await project([
    root,
    nested,
    step,
    { ...step, id: 'b_out', x: 240 },
    { ...step, id: 'b_sibling', parent: 'b_1', x: 280 },
  ])
  if (isRefusal(reply)) throw Error(reply.message)
  expect(reply.faults).toEqual([])
  expect(reply.notExact).toBeUndefined()
  const { deck } = readDeck(reply.bytes, 'Plan')
  expect(
    deck.slides.map((s) =>
      shapesOn(deck.tree(s.path)).map((shape) => [shape.kind === 'group' ? 'group' : shape.name, shape.groups.length]),
    ),
  ).toEqual([
    [
      ['group', 0],
      ['b_1', 1],
      ['group', 1],
      ['b_2', 2],
      ['b_3', 2],
      ['b_sibling', 1],
    ],
  ])
})
it('A02 refuses Board slide clipping without a renderer and rejects over-budget exports [cap:BO-49]', async () => {
  expect(await project([root, nested, { ...step, x: 200 }])).toHaveProperty('refused', 'unsupported')
  expect(
    await project([root, ...Array.from({ length: 500 }, (_, i) => ({ ...nested, id: 'b_child' + String(i) }))]),
  ).toHaveProperty('refused', 'invalid')
  expect(boardPowerPoint({ frames: ['b_1', 'b_1'], scale: 1 })).toHaveProperty('refused', 'invalid')
  expect(boardPowerPoint({ frames: ['b_1'], scale: Infinity })).toHaveProperty('refused', 'invalid')
  expect(boardPowerPoint({ frames: ['b_1', 'b_2'], scale: 0.125 })).toEqual({
    format: 'office',
    place: 'board.pptx:0.125:b_1,b_2',
  })
})
