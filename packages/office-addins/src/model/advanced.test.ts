import { isRefusal, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { expect, test } from 'vitest'
import { advanced } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

test('H02 computes both directions of a mixed segment bridge from selected cells [cap:XL03]', () => {
  const cells = [
    ['Driver', 'Price', 'Volume'],
    ['A', 30, -5],
    ['B', -15, 0],
  ]
  const forward = accepted(advanced('bridge', cells, 100))
  expect(forward.summary).toBe('100 → 110')
  expect(forward.marks.map((mark) => [mark.label, mark.value])).toEqual([
    ['A · Price', 30],
    ['A · Volume', -5],
    ['B · Price', -15],
    ['B · Volume', 0],
  ])
  expect(advanced('reverse', cells, 110)).toEqual(forward)
  expect(
    advanced(
      'bridge',
      [
        ['Step', 'Driver'],
        ['One', null],
      ],
      0,
    ),
  ).toMatchObject({ refused: 'invalid' })
})

test('H02 uses independent widths and total area for two Mekko modes [cap:XL03]', () => {
  const units = accepted(
    advanced(
      'units',
      [
        ['Group', 'Width', 'Units'],
        ['A', 2, 5],
        ['B', 3, 10],
      ],
      0,
    ),
  )
  expect(units.summary).toBe('Weighted mean 8')
  const data = [
    ['Group', 'P', 'Q'],
    ['A', 30, 10],
    ['B', 10, 50],
  ]
  const percent = accepted(advanced('percent', data, 0))
  const areas = percent.marks.map((mark) => mark.width * mark.height)
  expect(areas[0]).toBeCloseTo(0.3)
  expect(areas[2]).toBeCloseTo(0.1)
  expect(
    advanced(
      'units',
      [
        ['Group', 'Width', 'Value'],
        ['A', 0, 10],
      ],
      0,
    ),
  ).toMatchObject({ refused: 'invalid' })
})

test('H03 clips activities and preserves anchored milestones across calendar changes [cap:XL03]', () => {
  const data = [
    ['Task', 'Start', 'Finish'],
    ['Design', 45000, 45010],
    ['Sign off', 45010, 45010],
  ]
  const original = accepted(advanced('gantt', data, 0))
  const window = accepted(advanced('gantt', data, 0, [45002, 45008]))
  expect(window.marks).toMatchObject([{ left: 0, width: 1, label: 'Design' }])
  expect(original.marks[1]).toMatchObject({ label: 'Sign off', milestone: true, left: 1 })
  expect(
    advanced(
      'gantt',
      Schema.decodeUnknownSync(Schema.Array(Schema.Array(Schema.Union([Schema.String, Schema.Finite]))))(
        JSON.parse(JSON.stringify(data)),
      ),
      0,
    ),
  ).toEqual(original)
  expect(advanced('gantt', data, 0, [45001, 45000])).toMatchObject({ refused: 'invalid' })
})
