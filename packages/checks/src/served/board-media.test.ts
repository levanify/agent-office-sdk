import { boards } from '@office/board'
import { isRefusal, placeFrom, type Refusal } from '@office/core'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
function dots() {
  const image = new Uint8Array(62)
  image.set([66, 77, 62])
  image.set([54, 0, 0, 0, 40, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0], 10)
  image.set([0, 0, 255, 255, 0, 0], 54)
  return image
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
      upload: (id: string) => (id === 'up_local' ? dots() : undefined),
    }),
  }
}
const settle = { now, fresh: 'no' } as const
const ask = { what: 'object', place: undefined, after: undefined, limit: 10, role: 'viewer' } as const
const picture = { edit: 'insertPicture', x: 80, y: 100, width: 120, label: 'Dots', upload: 'up_local' }
const stroke = {
  edit: 'drawStroke',
  width: 4,
  colour: '#102040',
  samples: [
    { x: 0, y: 10, pressure: 1 },
    { x: 20, y: 50, pressure: 0.5 },
  ],
}

it('A02 T13 serves announced Board pictures from authorized bytes across resize and reopen without exposing uploads [cap:BO-09] [cap:CMD-BOARD-INSERT-PICTURE] [cap:CMD-BOARD-RESIZE-PICTURE]', () => {
  const basic = boardFrames({ layout: true })
  const blocked = basic.open(basic.empty('Default'))
  expect(blocked.request([picture], host().context(), settle)).toHaveProperty('refusal')
  const allows = ['insertPicture', 'resizePicture']
  const provider = boardFrames({ layout: true, allow: (name) => allows.includes(name) })
  expect(
    provider.edits
      .filter((item) => allows.includes(item.name))
      .map((item) => item.name)
      .sort(),
  ).toEqual(allows)
  const original = provider.open(provider.empty('Plan'))
  const context = host().context()
  expect(original.request([stroke], context, settle)).toHaveProperty('refusal')
  expect(original.request([picture], context, settle)).not.toHaveProperty('refusal')
  expect(original.request([{ edit: 'resizePicture', id: 'b_1', width: 200 }], context, settle)).not.toHaveProperty(
    'refusal',
  )
  const bytes = original.snapshotFor('viewer')
  const reopened = provider.open(bytes)
  const read = value(reopened.read(ask))
  expect(read.objects).toMatchObject([
    { id: 'b_1', text: 'Dots', frame: { width: 200, height: 100, picture: { type: 'image/bmp', across: 2, down: 1 } } },
  ])
  expect(JSON.stringify(read.objects)).not.toMatch(/data:|up_local|Qk0/)
  const local = value(boards.open(bytes, host()))
  expect(value(boards.media(local.reader, 'b_1')).bytes).toEqual(dots())
  expect(() => basic.open(bytes)).toThrow()
})

it('A02 T13 isolates Board stroke samples from lists and updates marks when editing only local pressure [cap:BO-10] [cap:CMD-BOARD-DRAW-STROKE] [cap:CMD-BOARD-SET-INK-POINT]', () => {
  const provider = boardFrames({ layout: true, allow: (name) => name === 'drawStroke' || name === 'setInkPoint' })
  const file = provider.open(provider.empty('Plan'))
  const context = host().context()
  expect(file.request([picture], context, settle)).toHaveProperty('refusal')
  expect(file.request([stroke], context, settle)).not.toHaveProperty('refusal')
  const mark = () => file.marks()(placeFrom('b_1'))
  const before = mark()
  expect(before).toBeDefined()
  const sample = { x: 22, y: 42, pressure: 0.75 }
  expect(file.request([{ edit: 'setInkPoint', id: 'b_1', index: 1, ...sample }], context, settle)).not.toHaveProperty(
    'refusal',
  )
  expect(mark()).not.toEqual(before)
  const reopened = provider.open(file.snapshotFor('viewer'))
  expect(JSON.stringify(value(reopened.read(ask)).objects)).not.toContain('samples')
  expect(value(reopened.read({ ...ask, place: 'b_1' })).objects).toMatchObject([
    { frame: { ink: { colour: '#102040', width: 4, count: 2, samples: [{ x: 2, y: 2, pressure: 1 }, sample] } } },
  ])
})
