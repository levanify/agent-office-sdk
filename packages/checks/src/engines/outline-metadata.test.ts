import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const file = 'xl/worksheets/sheet1.xml'
const options = { context: shelfContext }
const budget = () => workbooks.create('Costs', options)
type Book = ReturnType<typeof budget>
const archive = (book: Book) => OfficePackage.open(accepted(book.exportOffice()).bytes)
function edited(book: Book, edit: (text: string) => string) {
  const zip = archive(book),
    xml = zip.text(file) ?? '',
    updated = edit(xml)
  expect(updated).not.toBe(xml)
  zip.setBytes(file, new TextEncoder().encode(updated))
  return accepted(workbooks.importOffice(zip.save(), 'Costs.xlsx', options))
}
function hidden(book: Book) {
  const xml = archive(book).text(file) ?? ''
  return Array.from(xml.matchAll(/<row\b(?=[^>]*hidden="1")[^>]*\br="(\d+)"/g), (m) => Number(m[1]))
}
it('S08 bounds private outline details to the physical hidden rows and falls back to native markers [cap:SH-06]', () => {
  const book = budget()
  accepted(
    book.edit([
      { edit: 'setGroup', rows: 'Sheet1!2:5', level: 1, closed: true },
      { edit: 'setHidden', rows: 'Sheet1!3:3', hidden: true },
    ]),
  )
  const strip = (xml: string) => xml.replace(/<ext uri="urn:agent-office:worksheet:outlines:1"[^>]*>.*?<\/ext>/, '')
  for (const amend of [
    strip,
    (xml: string) => xml.replace('at="3" level="1"', 'at="3" level="2"'),
    (xml: string) => xml.replace('at="3"', 'at="1048577"'),
    (xml: string) => xml.replace('mask="1"', 'mask="255"'),
    (xml: string) => xml.replace(/<ao:row [^>]*\/>/, (row) => row.repeat(12)),
  ]) {
    const copy = edited(book, amend)
    expect(hidden(copy)).toEqual([2, 3, 4, 5])
    accepted(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!2:5', closed: false }]))
    expect(hidden(copy)).toEqual([])
    copy.dispose()
  }
  const stale = edited(book, (xml) => xml.replace('collapsed="1"', 'collapsed="0"'))
  accepted(stale.edit([{ edit: 'setGroup', rows: 'Sheet1!2:5', closed: false }]))
  expect(hidden(stale)).toEqual([2, 3, 4, 5])
  stale.dispose()
  book.dispose()
})
it('S08 preserves same-end summaries and zero-height lines without exposing them through a filter reset [cap:SH-06]', () => {
  const book = budget()
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Amount'], [1], [2], [3], [4], [5]] },
      { edit: 'setGroup', rows: 'Sheet1!2:5', level: 1 },
      { edit: 'setGroup', rows: 'Sheet1!4:5', level: 2, closed: true },
      { edit: 'setGroup', rows: 'Sheet1!2:5', closed: true },
      { edit: 'setSize', rows: 'Sheet1!3:3', size: 0 },
      {
        edit: 'setFilter',
        range: 'Sheet1!A1:A6',
        columns: [{ column: 'Amount', conditions: [{ is: 'greaterThan', value: 1 }] }],
      },
    ]),
  )
  const copy = accepted(workbooks.importOffice(archive(book).save(), 'Costs.xlsx', options))
  accepted(copy.edit([{ edit: 'setFilter', range: 'Sheet1!A1:A6', columns: null }]))
  expect(hidden(copy)).toEqual([2, 3, 4, 5])
  accepted(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!2:5', closed: false }]))
  expect(hidden(copy)).toEqual([3, 4, 5])
  accepted(copy.edit([{ edit: 'setGroup', rows: 'Sheet1!4:5', closed: false }]))
  expect(hidden(copy)).toEqual([3])
  accepted(copy.edit([{ edit: 'setHidden', rows: 'Sheet1!3:3', hidden: false }]))
  expect(hidden(copy)).toEqual([])
  copy.dispose()
  book.dispose()
})
