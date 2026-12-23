import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import {
  attribute,
  checkPackage,
  child,
  childrenOf,
  elementsOf,
  OfficePackage,
  readXml,
  type Element,
} from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
type Book = ReturnType<typeof workbooks.create>
const sales = { edit: 'setPivot', source: 'Sales', values: 'Amount', aggregate: 'sum' } as const
function orders(): Book {
  const book = workbooks.create('Orders', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Date', 'Region', 'Amount'],
          [45292, 'West', 5],
          [45383, 'East', 7],
          [45412, 'East', 9],
          [45658, 'West', 8],
          [null, 'East', 2],
        ],
      },
      { edit: 'setStyle', range: 'Sheet1!A2:A6', numberFormat: 'yyyy-mm-dd' },
      { edit: 'setTable', name: 'Sales', range: 'Sheet1!A1:C6' },
      { edit: 'addSheet', name: 'Summary' },
    ]),
  )
  return book
}
const read = (book: Book, at: string) =>
  accepted(accepted(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.value ?? null))
const leave = (book: Book) => accepted(book.exportOffice()).bytes
const open = (bytes: Uint8Array) => accepted(workbooks.importOffice(bytes, 'Orders.xlsx', host))
function parts(bytes: Uint8Array, folder: string): readonly Element[] {
  const file = OfficePackage.open(bytes)
  return file.paths
    .filter((path) => path.startsWith(folder) && path.endsWith('.xml'))
    .map((path) => readXml(file.text(path) ?? ''))
}
const entriesOf = (list: Element | undefined) => (list === undefined ? [] : elementsOf(list))
const numbers = (list: Element | undefined, name: string) =>
  childrenOf(list, name).map((entry) => Number(attribute(entry, 'x') ?? attribute(entry, 'v') ?? 0))

it('S11 S02 downloads quarters with the largest subtotal first as a native pivot that stays live after reimport [cap:SH-50]', () => {
  const book = orders()
  accepted(
    book.edit([
      { ...sales, at: 'Summary!B2', rows: 'Date', columns: 'Region', rowDates: 'quarter', rowOrder: 'largest' },
    ]),
  )
  const shown = [
    ['Date', 'East', 'West', 'Grand Total'],
    ['2024 Q2', 16, null, 16],
    ['2025 Q1', null, 8, 8],
    ['2024 Q1', null, 5, 5],
    ['(blank)', 2, null, 2],
    ['Grand Total', 18, 13, 31],
  ]
  expect(read(book, 'Summary!B3:E8')).toEqual(shown)
  const bytes = leave(book)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  const [cache] = parts(bytes, 'xl/pivotCache/pivotCacheDefinition'),
    fields = childrenOf(child(cache, 'cacheFields'), 'cacheField'),
    [date, , , derived] = fields,
    group = child(derived, 'fieldGroup')
  expect(fields.map((field) => attribute(field, 'name'))).toEqual(['Date', 'Region', 'Amount', 'Date (quarter)'])
  expect(attribute(child(date, 'fieldGroup'), 'par')).toBe('3')
  expect(entriesOf(child(date, 'sharedItems')).map((entry) => [entry.name, attribute(entry, 'v')])).toEqual([
    ['d', '2024-01-01T00:00:00'],
    ['d', '2024-04-01T00:00:00'],
    ['d', '2024-04-30T00:00:00'],
    ['d', '2025-01-01T00:00:00'],
    ['m', undefined],
  ])
  expect([attribute(derived, 'databaseField'), attribute(group, 'base')]).toEqual(['0', '0'])
  const names = entriesOf(child(group, 'groupItems')).map((entry) =>
    entry.name === 'm' ? null : attribute(entry, 'v'),
  )
  expect(numbers(child(group, 'discretePr'), 'x').map((index) => names[index])).toEqual([
    '2024 Q1',
    '2024 Q2',
    '2024 Q2',
    '2025 Q1',
    null,
  ])
  const [records] = parts(bytes, 'xl/pivotCache/pivotCacheRecords')
  expect(childrenOf(records, 'r').map((entry) => elementsOf(entry).length)).toEqual([3, 3, 3, 3, 3])
  const [pivot] = parts(bytes, 'xl/pivotTables/'),
    axis = childrenOf(child(pivot, 'pivotFields'), 'pivotField')
  expect(axis.map((field) => attribute(field, 'axis'))).toEqual([undefined, 'axisCol', undefined, 'axisRow'])
  expect(attribute(child(child(pivot, 'rowFields'), 'field'), 'x')).toBe('3')
  expect(attribute(axis[3], 'sortType')).toBe('descending')
  const order = numbers(child(axis[3], 'items'), 'item').slice(0, 4)
  expect(order.map((index) => names[index])).toEqual(['2024 Q2', '2025 Q1', '2024 Q1', null])
  const scope = child(child(child(axis[3], 'autoSortScope'), 'pivotArea'), 'references')
  expect(attribute(child(scope, 'reference'), 'field')).toBe('4294967294')

  const copy = open(bytes)
  expect(accepted(copy.pivots())).toEqual([
    expect.objectContaining({ state: 'current', rows: 'Date', rowDates: 'quarter', rowOrder: 'largest' }),
  ])
  expect(parts(leave(copy), 'xl/pivot')).toEqual(parts(bytes, 'xl/pivot'))
  accepted(
    copy.edit([
      { edit: 'setCells', at: 'Sheet1!C2', values: [[50]] },
      { edit: 'setPivot', at: 'Summary!B2' },
    ]),
  )
  expect(read(copy, 'Summary!B4:E4')).toEqual([['2024 Q1', null, 50, 50]])
  accepted(copy.undo())
  expect(read(copy, 'Summary!B3:E8')).toEqual(shown)
  accepted(copy.redo())
  const again = open(leave(copy))
  expect(read(again, 'Summary!B4:E4')).toEqual([['2024 Q1', null, 50, 50]])
  expect(accepted(again.pivotRows('Summary!E4')).rows.map((row) => row.place)).toEqual(['Sheet1!C2'])
  book.dispose()
  copy.dispose()
  again.dispose()
})
it('S11 S02 keeps months, years and plain dates of one table apart and refuses to adopt a changed grouping [cap:SH-50]', () => {
  const book = orders()
  accepted(
    book.edit([
      { ...sales, at: 'Summary!A1', rows: 'Region', columns: 'Date', columnDates: 'month' },
      { ...sales, at: 'Summary!A11', rows: 'Date', columns: 'Region', rowDates: 'year', rowOrder: 'smallest' },
      { ...sales, at: 'Summary!A21', rows: 'Date', columns: 'Region' },
      { ...sales, at: 'Summary!A31', rows: 'Region', columns: 'Date', columnDates: 'month', aggregate: 'max' },
    ]),
  )
  const bytes = leave(book)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  expect(parts(bytes, 'xl/pivotCache/pivotCacheDefinition')).toHaveLength(3)
  expect(parts(bytes, 'xl/pivotTables/')).toHaveLength(4)
  const copy = open(bytes)
  expect(accepted(copy.pivots()).map((p) => [p.state, p.rowDates, p.columnDates, p.rowOrder])).toEqual([
    ['current', undefined, 'month', undefined],
    ['current', 'year', undefined, 'smallest'],
    ['current', undefined, undefined, undefined],
    ['current', undefined, 'month', undefined],
  ])
  expect(read(copy, 'Summary!A2:G2')).toEqual([
    ['Region', '2024-01', '2024-04', '2025-01', '(blank)', 'Grand Total', null],
  ])
  expect(read(copy, 'Summary!A13:A16')).toEqual([['(blank)'], [2025], [2024], ['Grand Total']])
  const file = OfficePackage.open(bytes),
    path = file.paths.find((name) => name.startsWith('xl/pivotCache/pivotCacheDefinition')) ?? '',
    xml = file.text(path) ?? ''
  expect(xml).toContain('2024-04')
  file.setBytes(path, new TextEncoder().encode(xml.replace('2024-04', 'Spring')))
  const other = open(file.save(1))
  expect(accepted(other.pivots())).toEqual([])
  expect(read(other, 'Summary!A2:B2')).toEqual([['Region', '2024-01']])
  expect(OfficePackage.open(leave(other)).text(path)).toContain('Spring')
  book.dispose()
  copy.dispose()
  other.dispose()
})
