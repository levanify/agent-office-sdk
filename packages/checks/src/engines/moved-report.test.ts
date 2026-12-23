import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('S04 follows a complete chart, sparkline and pivot source across row and column moves, undo and reopen [cap:SH-02]', () => {
  const host = { context: shelfContext }
  const book = workbooks.create('Sales', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Quarter', 'Sales'],
          ['West', 'Q1', 10],
          ['East', 'Q2', 20],
          ['North', 'Q3', 30],
        ],
      },
      { edit: 'addSheet', name: 'Summary' },
      { edit: 'addSheet', name: 'Other' },
    ]),
  )
  accepted(
    book.edit([
      { edit: 'addChart', name: 'Trend', kind: 'column', on: 'Summary!F10', data: { range: 'Sheet1!B1:C4' } },
    ]),
  )
  accepted(book.edit([{ edit: 'setSparkline', target: 'Summary!A9', source: 'Sheet1!C2:C4', kind: 'column' }]))
  accepted(
    book.edit([
      {
        edit: 'setPivot',
        at: 'Summary!F1',
        source: 'Sheet1!A1:C4',
        rows: 'Region',
        columns: 'Quarter',
        values: 'Sales',
      },
    ]),
  )
  const check = (view: typeof book, range: string, line: string) => {
    expect(accepted(view.pivots())[0]).toMatchObject({ source: 'Sheet1!' + range, state: 'current' })
    expect(accepted(view.objects('Summary!A9')).objects[0]?.cell?.sparkline?.source).toBe('Sheet1!' + line)
    const chart = accepted(view.outline('Summary!Trend')).outline[0]?.title
    for (const name of ['Q1', 'Q2', 'Q3']) expect(chart).toContain(name)
  }
  check(book, 'A1:C4', 'C2:C4')
  accepted(book.edit([{ edit: 'moveAxes', range: 'Other!3:3', before: 'Other!7:7' }]))
  check(book, 'A1:C4', 'C2:C4')
  accepted(book.edit([{ edit: 'moveAxes', range: 'Sheet1!1:4', before: 'Sheet1!7:7' }]))
  check(book, 'A3:C6', 'C4:C6')
  accepted(book.edit([{ edit: 'moveAxes', range: 'Sheet1!A:C', before: 'Sheet1!F:F' }]))
  check(book, 'C3:E6', 'E4:E6')
  accepted(book.undo())
  check(book, 'A3:C6', 'C4:C6')
  accepted(book.undo())
  check(book, 'A1:C4', 'C2:C4')
  accepted(book.redo())
  accepted(book.redo())
  check(workbooks.open(accepted(book.save()), host), 'C3:E6', 'E4:E6')
  const xlsx = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Sales.xlsx', host))
  check(xlsx, 'C3:E6', 'E4:E6')
})
