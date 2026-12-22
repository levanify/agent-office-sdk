import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const options = { context: shelfContext }
function budget() {
  const book = workbooks.create('Budget', options)
  accepted(
    book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Amount'], [10], [20], [30], [40], [50], [60], [70]] }]),
  )
  return book
}
type Book = ReturnType<typeof budget>
const file = 'xl/worksheets/sheet1.xml'
const archive = (book: Book) => OfficePackage.open(accepted(book.exportOffice()).bytes)
const excel = (book: Book) =>
  accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Budget.xlsx', options))
const native = (book: Book) => workbooks.open(accepted(book.save()), options)
function lines(book: Book, axis: 'row' | 'col', flag = 'hidden') {
  const xml = archive(book).text(file) ?? '',
    found: number[] = []
  for (const [tag] of xml.matchAll(axis === 'row' ? /<row\b[^>]*>/g : /<col\b[^>]*>/g)) {
    if (!tag.includes(flag + '="1"')) continue
    const from = Number(/\b(?:r|min)="(\d+)"/.exec(tag)?.[1]),
      to = Number(/\bmax="(\d+)"/.exec(tag)?.[1] ?? from)
    for (let key = from; key <= to; key++) found.push(key)
  }
  return found
}
it('S08 keeps manual and inner hiding when a closed row group grows and its parent reopens [cap:SH-06]', () => {
  const book = budget()
  accepted(
    book.edit([
      { edit: 'setGroup', rows: 'Sheet1!2:6', level: 1 },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { edit: 'setGroup', rows: 'Sheet1!3:4', level: 2, closed: true },
      { edit: 'setGroup', rows: 'Sheet1!2:6', closed: true },
    ]),
  )
  expect(lines(book, 'row')).toEqual([2, 3, 4, 5, 6])
  accepted(book.edit([{ edit: 'insertRows', before: 'Sheet1!4', count: 1 }]))
  expect(lines(book, 'row')).toEqual([2, 3, 4, 5, 6, 7])
  expect(lines(book, 'row', 'collapsed')).toEqual([6, 8])
  for (const copy of [native(book), excel(book)]) {
    accepted(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!2:7', closed: false }]))
    expect(lines(copy, 'row')).toEqual([2, 3, 4, 5])
    expect(lines(copy, 'row', 'collapsed')).toEqual([6])
    accepted(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!3:5', closed: false }]))
    expect(lines(copy, 'row')).toEqual([2])
    accepted(copy.undo())
    expect(lines(copy, 'row')).toEqual([2, 3, 4, 5])
    accepted(copy.redo())
    expect(lines(copy, 'row')).toEqual([2])
    copy.dispose()
  }
  book.dispose()
})
it('S08 opens an outer column group without exposing its nested or independently hidden columns [cap:SH-06]', () => {
  const book = budget()
  accepted(
    book.edit([
      { edit: 'setGroup', columns: 'Sheet1!B:G', level: 1 },
      { edit: 'setHidden', columns: 'Sheet1!B:B', hidden: true },
      { edit: 'setGroup', columns: 'Sheet1!D:E', level: 2, closed: true },
      { edit: 'setGroup', columns: 'Sheet1!B:G', closed: true },
    ]),
  )
  accepted(book.edit([{ edit: 'setGroup', columns: 'Sheet1!B:G', closed: false }]))
  expect(lines(book, 'col')).toEqual([2, 4, 5])
  accepted(book.edit([{ edit: 'insertColumns', before: 'Sheet1!E:E', count: 1 }]))
  const copy = excel(book)
  expect(lines(copy, 'col')).toEqual([2, 4, 5, 6])
  expect(lines(copy, 'col', 'collapsed')).toEqual([7])
  accepted(copy.edit([{ edit: 'setGroup', columns: 'Sheet1!D:F', closed: false }]))
  expect(lines(copy, 'col')).toEqual([2])
  copy.dispose()
  book.dispose()
})
it('S08 preserves independent filter and manual causes through mixed outline changes and XLSX [cap:SH-06]', () => {
  const book = budget(),
    range = 'Sheet1!A1:A8'
  accepted(
    book.edit([
      { edit: 'setGroup', rows: 'Sheet1!2:6', level: 1 },
      { edit: 'setHidden', rows: 'Sheet1!3:3', hidden: true },
      { edit: 'setFilter', range, columns: [{ column: 'Amount', conditions: [{ is: 'greaterThan', value: 25 }] }] },
      { edit: 'setGroup', rows: 'Sheet1!2:6', closed: true },
    ]),
  )
  accepted(book.edit([{ edit: 'setHidden', rows: 'Sheet1!5:5', hidden: false }]))
  expect(lines(book, 'row')).toEqual([2, 3, 4, 5, 6])
  for (const copy of [native(book), excel(book)]) {
    accepted(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!2:6', closed: false }]))
    expect(lines(copy, 'row')).toEqual([2, 3])
    accepted(copy.edit([{ edit: 'setFilter', range, columns: null }]))
    expect(lines(copy, 'row')).toEqual([3])
    accepted(copy.edit([{ edit: 'setHidden', rows: 'Sheet1!3:3', hidden: false }]))
    expect(lines(copy, 'row')).toEqual([])
    copy.dispose()
  }
  book.dispose()
})
it('S08 uses summary markers above and to the left when the imported outline specifies those directions [cap:SH-06]', () => {
  const book = budget(),
    zip = archive(book),
    xml = zip.text(file) ?? ''
  const outline = '<outlinePr summaryBelow="0" summaryRight="0"/>'
  const changed = xml.includes('</sheetPr>')
    ? xml.replace('</sheetPr>', outline + '</sheetPr>')
    : xml.replace('<dimension', '<sheetPr>' + outline + '</sheetPr><dimension')
  zip.setBytes(file, new TextEncoder().encode(changed))
  const copy = accepted(workbooks.importOffice(zip.save(), 'Summary.xlsx', options))
  accepted(
    copy.edit([
      { edit: 'setGroup', columns: 'Sheet1!C:F', level: 1, closed: true },
      { edit: 'setGroup', rows: 'Sheet1!3:6', level: 1, closed: true },
    ]),
  )
  expect(lines(copy, 'row', 'collapsed')).toEqual([2])
  expect(lines(copy, 'col', 'collapsed')).toEqual([2])
  const reopened = excel(copy)
  accepted(
    reopened.edit([
      { edit: 'setGroup', rows: 'Sheet1!3:6', closed: false },
      { edit: 'setGroup', columns: 'Sheet1!C:F', closed: false },
    ]),
  )
  expect(lines(reopened, 'row')).toEqual([])
  expect(lines(reopened, 'col')).toEqual([])
  expect(lines(reopened, 'row', 'collapsed')).toEqual([])
  expect(lines(reopened, 'col', 'collapsed')).toEqual([])
  reopened.dispose()
  copy.dispose()
  book.dispose()
})
