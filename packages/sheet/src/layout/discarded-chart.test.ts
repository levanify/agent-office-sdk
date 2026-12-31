import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { columnKey, rowKey } from '../model/ids.ts'
import { Drawing } from '../model/sheet-parts.ts'
import { DrawnObjects } from './drawn-objects.ts'

it('R03 releases old chart geometry after canceling an unseen replacement [cap:GATE-530]', () => {
  const corner = (r: number, c: number) => ({ row: rowKey(r), column: columnKey(c), right: 0, down: 0 })
  const chart = Schema.decodeUnknownSync(Drawing)({
    id: 'g_1',
    name: 'History',
    kind: 'chart',
    anchor: { from: corner(8, 3), to: corner(16, 6), follows: 'both' },
  })
  const frame = { x: 20, y: 30, width: 300, height: 150 }
  const pictures = new DrawnObjects(
    (drawing, size, previous) =>
      previous ?? {
        chartKey: drawing.name + String(size.width),
        readsCells: true,
        instructions: [],
        notExact: [],
      },
  )
  const first = pictures.of(chart, frame)
  pictures.changed()
  expect(pictures.of(chart, frame, 'upcoming') === first).toBe(true)
  expect(pictures.of(chart, frame) === first).toBe(true)
  for (const width of [frame.width, 401]) {
    const visible = pictures.of(chart, frame)
    pictures.changed()
    pictures.of(chart, { ...frame, width }, 'upcoming')
    pictures.forgetUpcoming()
    const again = pictures.of(chart, frame)
    expect(again).toEqual(visible)
    expect(again === visible).toBe(false)
  }
})
