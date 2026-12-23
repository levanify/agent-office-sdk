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

it('S01 leaves in each text what TRIM gives for it when its spaces are cleaned in place [cap:SH-28]', () => {
  const book = workbooks.create('Imported', author),
    read = (at: string) => done(done(book.range(at)).read()).cells.map(([cell]) => cell?.value ?? null)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['  North   East ', '=TRIM(A1)'],
          ['South', '=TRIM(A2)'],
          [' One  two \n three ', '=TRIM(A3)'],
        ],
      },
    ]),
  )
  const typed = read('Sheet1!A1:A3'),
    trimmed = read('Sheet1!B1:B3')
  expect(trimmed[0]).toBe('North East')
  book.edit([{ edit: 'clearCells', range: 'Sheet1!A1:A3', what: 'spaces' }])
  expect(read('Sheet1!A1:A3')).toEqual(trimmed)
  done(book.undo())
  expect(read('Sheet1!A1:A3')).toEqual(typed)
  book.dispose()
})
