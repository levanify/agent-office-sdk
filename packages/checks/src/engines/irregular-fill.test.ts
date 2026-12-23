import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

let next = 0
const author = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('S19 continues uneven numbers along their best line and copies uneven words, down and up [cap:SH-08]', () => {
  const book = workbooks.create('Uneven', author),
    column = (letter: string) =>
      done(done(book.range(`Sheet1!${letter}1:${letter}7`)).read()).cells.map(([cell]) =>
        typeof cell?.value === 'number' ? Math.round(cell.value * 10_000) / 10_000 : cell?.value,
      )
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A3',
        values: [
          [1, 'Mon'],
          [2, 'Tue'],
          [4, 'Fri'],
        ],
      },
      { edit: 'fillCells', range: 'Sheet1!A3:B7', direction: 'down', mode: 'series', from: 3 },
      { edit: 'fillCells', range: 'Sheet1!A1:B5', direction: 'up', mode: 'series', from: 3 },
    ]),
  )
  expect(column('A')).toEqual([-2.1667, -0.6667, 1, 2, 4, 5.3333, 6.8333])
  expect(column('B')).toEqual(['Tue', 'Fri', 'Mon', 'Tue', 'Fri', 'Mon', 'Tue'])
  done(book.undo())
  expect(column('A').filter((value) => typeof value === 'number')).toEqual([])
  book.dispose()
})
