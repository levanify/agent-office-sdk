import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let count = 0
  return { context: () => ({ now: '2026-12-20T11:00:00.000Z', author: 'owner', ids: { next: () => 'row' + ++count }, linked: () => undefined, upload: () => undefined }) }
}
const pivot = { edit: 'setPivot', at: 'Sheet1!G2', source: 'Sheet1!A1:C4', rows: 'Region', columns: 'Quarter', values: 'Sales' } as const
function data() {
  const book = workbooks.create('Sales', host())
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Region', 'Quarter', 'Sales'], ['West', 'Q2', 5], ['East', 'Q1', 7], ['East', 'Q1', 9], ['Outside', 'Q1', 11]] }]))
  return book
}

it('N05 S11 gets visible pivot totals by their field and member even after sorting, refresh and undo', () => {
  const book = data()
  const answers = (current: typeof book) => value(value(current.range('Sheet1!A9:A15')).read()).cells.map((line) => line[0]?.error ?? line[0]?.value)
  value(book.edit([pivot]))
  const values = [
    ['=GETPIVOTDATA("Sales",G2)'],
    ['=GETPIVOTDATA("Sum of Sales",H4,"Quarter","Q1")'],
    ['=GETPIVOTDATA("Sales",G2,"region","West")'],
    ['=GETPIVOTDATA("Sales",G2,"Quarter","Q1","Region","East")'],
    ['=GETPIVOTDATA("Sales",G2,"Region","Missing")'],
    ['=GETPIVOTDATA("Cost",G2)'],
    ['=GETPIVOTDATA("Sales",B3)'],
  ]
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A9', values }]))
  const expected = [21, 16, 5, 16, '#REF!', '#REF!', '#REF!']
  expect(answers(book)).toEqual(expected)
  const again = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Regions.xlsx', host()))
  expect(answers(again)).toEqual(expected)
  value(again.edit([{ edit: 'setPivot', at: pivot.at, remove: true }]))
  expect(answers(again)).toEqual(Array.from({ length: 7 }, () => '#REF!'))
  value(again.undo())
  expect(answers(again)).toEqual(expected)
  value(again.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[99]] }, { edit: 'setPivot', at: pivot.at }]))
  expect(answers(again)).toEqual([115, 16, 99, 16, '#REF!', '#REF!', '#REF!'])
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[25]] }, { edit: 'setPivot', at: pivot.at, rowOrder: 'largest' }]))
  expect(answers(book)).toEqual([41, 16, 25, 16, '#REF!', '#REF!', '#REF!'])
  value(book.undo())
  expect(answers(book)).toEqual(expected)
  value(book.edit([{ edit: 'setPivot', at: pivot.at, filter: { field: 'Region', members: ['East'] } }]))
  expect(answers(book)).toEqual([16, 16, '#REF!', 16, '#REF!', '#REF!', '#REF!'])
  value(book.undo())
  expect(answers(book)).toEqual(expected)
})

it('N22 S11 reads the visible results of an imported row-only report by field name without taking over the native cache', async () => {
  const bytes = await readFile(new URL('../../../../reference/apache-poi/test-data/spreadsheet/54436.xlsx', import.meta.url))
  const book = value(workbooks.importOffice(new Uint8Array(bytes), 'Categories.xlsx', host()))
  const values = [
    ['=GETPIVOTDATA("Score",A8,"Category","Category 2")'],
    ['=GETPIVOTDATA("Sum of Score",B9)'],
    ['=GETPIVOTDATA("Sum of Score",A8,"Category","Missing")'],
    ['=GETPIVOTDATA("Sum of Score",A8,"Other","Category 1")'],
    ['=GETPIVOTDATA("Sum of Score",A8,"category","category 1")'],
  ]
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!E1', values }]))
  const answers = (session: typeof book) => value(value(session.range('Sheet1!E1:E5')).read()).cells.map((row) => row[0]?.error ?? row[0]?.value)
  const expected = [12, 15, '#REF!', '#REF!', 3]
  expect(answers(book)).toEqual(expected)
  expect(answers(workbooks.open(value(book.save()), host()))).toEqual(expected)
  const again = value(workbooks.importOffice(value(book.exportOffice()).bytes, 'Categories.xlsx', host()))
  expect(answers(again)).toEqual(expected)
})
