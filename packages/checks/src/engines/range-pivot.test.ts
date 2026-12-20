import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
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

it('S11 keeps bounded source identities without turning cells into a table and reopens a shared native cache', () => {
  const book = data()
  value(book.edit([pivot, { ...pivot, at: 'Sheet1!M2', aggregate: 'count' }]))
  expect(value(value(book.range('Sheet1!J6')).read()).cells[0]?.[0]?.value).toBe(21)
  const bytes = value(book.exportOffice()).bytes, pack = OfficePackage.open(bytes)
  expect(pack.paths.filter((p) => p.startsWith('xl/tables/'))).toHaveLength(0)
  expect(pack.paths.filter((p) => /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(p))).toHaveLength(1)
  const copy = value(workbooks.importOffice(bytes, 'Budget.xlsx', host()))
  expect(value(copy.pivots()).map((p) => p.source)).toEqual([pivot.source, pivot.source])
  value(copy.edit([{ edit: 'setCells', at: 'Sheet1!C3', values: [[10]] }]))
  expect(value(copy.pivots()).map((p) => [p.aggregate, p.state])).toEqual([['sum', 'stale'], ['count', 'current']])
  value(copy.edit([{ edit: 'setPivot', at: pivot.at }]))
  expect(value(value(copy.range('Sheet1!J6')).read()).cells[0]?.[0]?.value).toBe(24)
  value(copy.undo())
  expect(value(value(copy.range('Sheet1!J6')).read()).cells[0]?.[0]?.value).toBe(21)
  value(book.edit([{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Old sales' }]))
  expect(value(book.pivots())[0]?.source).toBe("'Old sales'!A1:C4")
})

it('S11 refuses duplicate headings, unbounded sources and a destination overlapping the source', () => {
  const book = data()
  for (const source of ['Sheet1!A:C', 'Sheet1!A1:C1', 'Sheet1!A1:C1048576', 'Sheet1!A1:D4']) expect(book.edit([{ ...pivot, source }])).toHaveProperty('refused')
  expect(book.edit([{ ...pivot, at: 'Sheet1!B2' }])).toHaveProperty('refused', 'in_the_way')
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [['REGION']] }]))
  expect(book.edit([pivot])).toHaveProperty('refused', 'invalid')
  expect(value(book.pivots())).toEqual([])
})
