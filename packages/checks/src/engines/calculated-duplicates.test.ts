import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-23T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, at: string) =>
  done(done(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.value ?? null))

it('S03 compares duplicate keys by their calculated result and keeps the row that formulas elsewhere use [cap:SH-26]', () => {
  const book = workbooks.create('Orders', author()),
    rows = 'Sheet1!A1:C6',
    duplicates = { keys: ['A', 'B'] }
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Code', 'Team', 'Owner'],
          ['=1+1', 'East', 'First'],
          [2, '="ea"&"st"', 'Repeat'],
          ['="2"', 'East', 'Text'],
          ['=1/0', null, 'Broken'],
          ['=2/0', null, 'Broken twin'],
        ],
      },
      { edit: 'setCells', at: 'Sheet1!E1', values: [['=C4']] },
    ]),
  )
  expect(done(book.objects(rows, { duplicates })).objects).toMatchObject([
    { place: 'Sheet1!3:3', text: 'Sheet1!2:2' },
    { place: 'Sheet1!6:6', text: 'Sheet1!5:5' },
  ])
  done(book.edit([{ edit: 'deleteRows', rows, duplicates }]))
  expect(read(book, 'Sheet1!C1:C4')).toEqual([['Owner'], ['First'], ['Text'], ['Broken']])
  expect(read(book, 'Sheet1!E1')).toEqual([['Text']])
  done(book.undo())
  expect(read(book, 'Sheet1!C2:C6')).toEqual([['First'], ['Repeat'], ['Text'], ['Broken'], ['Broken twin']])
  book.dispose()
})

it('S03 removes every second row from a list of 24,000 and restores it in one step [cap:SH-26]', () => {
  const book = workbooks.create('Long list', author()),
    count = 24_000,
    last = `Sheet1!A${count + 1}`,
    rows = `Sheet1!A1:B${count + 1}`,
    values = Array.from({ length: count }, (_, i) => [`Order ${Math.floor(i / 2)}`, i])
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Order', 'Line'], ...values] }]))
  done(book.edit([{ edit: 'deleteRows', rows, duplicates: { keys: ['A'], keep: 'last' } }]))
  expect(read(book, `Sheet1!A${count / 2}:B${count / 2 + 2}`)).toEqual([
    ['Order 11998', 23_997],
    ['Order 11999', 23_999],
    [null, null],
  ])
  done(book.undo())
  expect(read(book, last)).toEqual([['Order 11999']])
  book.dispose()
}, 60_000)
