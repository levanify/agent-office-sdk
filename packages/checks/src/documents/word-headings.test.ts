import { expect, it } from 'vitest'
import { movedHeadings, reopenedHeadings } from './word-headings.ts'

it('W02 resolves moved duplicate Heading 3 targets at separate Word paragraph positions [cap:DO-16]', () => {
  const { before, moved, bytes } = movedHeadings()
  const ids = before.map((heading) => heading.id)
  expect(new Set(ids).size).toBe(4)
  expect(moved.map((heading) => heading.id)).toEqual([ids[2], ids[3], ids[0], ids[1]])
  const expected = [
    { paragraph: 1, start: 0, text: 'Sales', depth: 1, parent: 0, following: 'Profit' },
    { paragraph: 2, start: 6, text: 'Profit', depth: 3, parent: 1, following: 'South' },
    { paragraph: 4, start: 19, text: 'Sales', depth: 1, parent: 0, following: 'Profit' },
    { paragraph: 5, start: 25, text: 'Profit', depth: 3, parent: 4, following: 'North' },
  ]
  expect(moved).toMatchObject(expected)
  const reopened = reopenedHeadings(bytes)
  expect(new Set(reopened.map((heading) => heading.id)).size).toBe(4)
  expect(reopened).toMatchObject(expected)
})
