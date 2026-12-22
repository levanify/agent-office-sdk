import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

const far = 1_000_000_000_000
const root = {
  id: 'b_1',
  parent: null,
  x: far,
  y: -far,
  width: 200,
  height: 100,
  label: 'East',
  clip: true,
  locked: false,
}
const child = { ...root, id: 'b_2', parent: root.id, label: 'Detail', x: 160, y: 20, width: 80, height: 30 }
const other = { ...root, id: 'b_3', label: 'West', x: -far, y: far }
const camera = { center: { x: far + 200, y: -far + 25 }, width: 40, height: 20, zoom: 2 }
const place = (input: unknown) => 'board.viewport:' + JSON.stringify(input)
const read = { what: 'object', role: 'viewer', after: undefined, limit: 10, place: place(camera) } as const

it('T01 shows only intersecting Board frames at full world bounds including clipped edge contact [cap:BO-01]', () => {
  const bytes = new TextEncoder().encode(JSON.stringify({ version: 1, title: 'Plan', frames: [root, child, other] }))
  const file = boardFrames().open(bytes),
    before = file.save()
  const result = file.read(read)
  expect(result).toMatchObject({
    objects: [
      { id: root.id, frame: { x: far, y: -far, width: 200, height: 100 } },
      { id: child.id, frame: { x: far + 160, y: -far + 20, width: 80, height: 30, parent: root.id } },
    ],
  })
  const at = (x: number) =>
    file.read({ ...read, place: place({ ...camera, center: { x: far + x, y: camera.center.y } }) })
  expect(at(210)).toMatchObject({ objects: [{ id: root.id }, { id: child.id }] })
  expect(at(210.25)).toMatchObject({ objects: [] })
  expect(file.read({ ...read, limit: 1 })).toMatchObject({ objects: [{ id: root.id }], next: '1' })
  expect(file.read({ ...read, limit: 1, after: '1' })).toMatchObject({ objects: [{ id: child.id }] })
  expect(file.read({ ...read, what: 'outline', place: undefined })).toMatchObject({
    notes: [expect.stringContaining('board.viewport:')],
  })
  for (const bad of [
    'board.viewport:',
    'board.viewport:{',
    place([]),
    place({ ...camera, zoom: '2' }),
    place({ ...camera, width: 0 }),
    place({ ...camera, unknown: 1 }),
    place({ ...camera, zoom: 1e200 }),
    place(camera) + ' '.repeat(2000),
  ]) {
    expect(file.read({ ...read, place: bad })).toHaveProperty('refused', 'invalid')
  }
  expect(file.read({ ...read, what: 'content' })).toHaveProperty('refused', 'invalid')
  expect(file.read({ ...read, place: 'b_missing' })).toHaveProperty('refused', 'deleted')
  expect(file.save()).toEqual(before)
})
