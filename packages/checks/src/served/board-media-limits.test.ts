import { isRefusal, type Refusal } from '@office/core'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

const now = '2026-12-19T00:00:00Z'
const settle = { now, fresh: 'no' } as const
const read = { what: 'object', place: 'b_1', after: undefined, limit: 1, role: 'viewer' } as const
function open() {
  const provider = boardFrames({ layout: true, allow: (name) => name === 'insertPicture' || name === 'drawStroke' })
  let next = 0
  return {
    file: provider.open(provider.empty('Plan')),
    provider,
    context: {
      now,
      author: 'u_1',
      ids: { next: () => String(++next) },
      linked: () => undefined,
      upload: () => undefined,
    },
  }
}
it('A09 rejects an image beyond two MiB without retaining it and accepts the exact inline byte limit [cap:BO-09] [cap:CMD-BOARD-INSERT-PICTURE]', () => {
  const { file, provider, context } = open()
  const bytes = new Uint8Array(2 * 1024 * 1024)
  bytes.set([66, 77, 0, 0, 32])
  bytes.set([54, 0, 0, 0, 40, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0], 10)
  bytes.set([0, 0, 255, 255, 0, 0], 54)
  const large = new Uint8Array(bytes.length + 1)
  large.set(bytes)
  large[2] = 1
  const picture = { edit: 'insertPicture', x: 0, y: 0, width: 40, label: 'Photo', upload: 'local' }
  const before = file.snapshotFor('viewer')
  expect(file.request([picture], { ...context, upload: () => large }, settle)).toHaveProperty('refusal')
  expect(file.snapshotFor('viewer')).toEqual(before)
  expect(file.request([picture], { ...context, upload: () => bytes }, settle)).not.toHaveProperty('refusal')
  const saved = provider.open(file.snapshotFor('viewer'))
  expect(value(saved.read(read)).objects).toMatchObject([
    { id: 'b_1', frame: { width: 40, height: 20, picture: { across: 2, down: 1 } } },
  ])
})
it('A09 retains all 4096 editable points through reopen and refuses a larger stroke atomically [cap:BO-10] [cap:CMD-BOARD-DRAW-STROKE]', () => {
  const { file, provider, context } = open()
  const samples = Array.from({ length: 4096 }, (_, x) => ({ x, y: 2 * x, pressure: 0.25 }))
  const stroke = { edit: 'drawStroke', width: 2, colour: '#224466', samples }
  const before = file.snapshotFor('viewer')
  expect(
    file.request([{ ...stroke, samples: [...samples, { x: 4096, y: 0, pressure: 1 }] }], context, settle),
  ).toHaveProperty('refusal')
  expect(file.snapshotFor('viewer')).toEqual(before)
  expect(file.request([stroke], context, settle)).not.toHaveProperty('refusal')
  const saved = provider.open(file.snapshotFor('viewer'))
  expect(value(saved.read(read)).objects?.[0]?.frame?.ink?.samples).toEqual(
    samples.map(({ x, y, pressure }) => ({ x: x + 1, y: y + 1, pressure })),
  )
})
