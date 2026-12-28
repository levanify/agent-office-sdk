import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { workbooks } from '../../public.ts'

const host = { context: shelfContext }
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const withTrend = () => {
  const book = workbooks.create('Trends', host)
  done(
    book.edit([
      { edit: 'addSheet', name: 'Two' },
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2, 3],
          [4, 5, 6],
        ],
      },
    ]),
  )
  done(book.edit([{ edit: 'setSparkline', target: 'Sheet1!E1', source: 'Sheet1!A1:C1', shared: true }]))
  return book
}
const trends = (book: ReturnType<typeof withTrend>, sheet: string): readonly string[] =>
  done(book.objects(`${sheet}!A1:H9`)).objects.flatMap((one) =>
    one.kind === 'cell' && one.cell.sparkline !== undefined ? [`${one.place} ${one.cell.sparkline.source}`] : [],
  )

it.each([
  [
    'copy',
    'Sheet1!E1',
    'Sheet1!E2:E3',
    ['Sheet1!E1 Sheet1!A1:C1', 'Sheet1!E2 Sheet1!A2:C2', 'Sheet1!E3 Sheet1!A3:C3'],
    [],
  ],
  ['copy', 'Sheet1!E1', 'Two!E2', ['Sheet1!E1 Sheet1!A1:C1'], ['Two!E2 Sheet1!A2:C2']],
  ['copy', 'Sheet1!E1', 'Two!B1', ['Sheet1!E1 Sheet1!A1:C1'], []],
  ['copy', 'Sheet1!A1', 'Sheet1!E1', [], []],
  ['move', 'Sheet1!E1', 'Sheet1!F5', ['Sheet1!F5 Sheet1!A1:C1'], []],
  ['move', 'Sheet1!E1', 'Two!B2', [], ['Two!B2 Sheet1!A1:C1']],
  ['move', 'Sheet1!A1:E1', 'Two!B2', [], ['Two!F2 Two!B2:D2']],
])('S14 a %s takes the inline trend of %s along to %s, as Excel does', (way, from, to, first, second) => {
  const book = withTrend()
  done(book.edit([way === 'copy' ? { edit: 'copyCells', from, to } : { edit: 'moveCells', from, to }]))
  expect([trends(book, 'Sheet1'), trends(book, 'Two')]).toEqual([first, second])
  done(book.undo())
  expect([trends(book, 'Sheet1'), trends(book, 'Two')]).toEqual([['Sheet1!E1 Sheet1!A1:C1'], []])
})
