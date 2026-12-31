import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { columnKey, rowKey } from '../model/ids.ts'
import { Drawing } from '../model/sheet-parts.ts'
import { DrawnObjects } from './drawn-objects.ts'

function chart(id: string, row: number): Drawing {
  const corner = (r: number, c: number) => ({ row: rowKey(r), column: columnKey(c), right: 0, down: 0 })
  return Schema.decodeUnknownSync(Drawing)({
    id,
    name: id,
    kind: 'chart',
    anchor: { from: corner(row, 2), to: corner(row + 10, 8), follows: 'both' },
  })
}

it('R03 scrolling consumes one prepared chart and rebuilds displaced, edited and resized charts [cap:GATE-530]', () => {
  const builds: string[] = []
  const pictures = new DrawnObjects((drawing) => {
    builds.push(drawing.name)
    return { readsCells: true, instructions: [], notExact: [] }
  })
  const visible = chart('g_1', 1),
    near = chart('g_2', 40),
    far = chart('g_3', 100)
  const frame = { x: 45, y: 15, width: 270, height: 150 }
  const first = pictures.of(visible, frame)
  pictures.of(far, frame, 'upcoming')
  const next = pictures.of(near, frame, 'upcoming')
  expect(pictures.of(near, frame)).toBe(next)
  expect(pictures.of(visible, frame)).toBe(first)
  pictures.of(far, frame)
  expect(builds).toEqual(['g_1', 'g_3', 'g_2', 'g_3'])
  pictures.changed()
  const before = pictures.of(near, frame, 'upcoming')
  pictures.changed()
  expect(pictures.of(near, frame)).not.toBe(before)
  const resized = pictures.of(far, frame, 'upcoming')
  expect(pictures.of(far, { ...frame, width: 400 })).not.toBe(resized)
  const renamed = chart('g_2', 40)
  expect(pictures.of(renamed, frame)).not.toBe(pictures.of(near, frame))
  pictures.changed()
  const previous = pictures.of(near, frame, 'upcoming')
  pictures.forgetUpcoming()
  expect(pictures.of(near, frame)).not.toBe(previous)
})
