import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function done<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw new Error(reply.message)
  return reply
}
const options = { context: shelfContext }
const sheet = 'Sheet1',
  from = 'Sheet1!A1',
  to = 'Sheet1!B1'
const format = { edit: 'copyCells', from, to, what: 'formats' } satisfies WorkbookEdit
const rule = { edit: 'protectSheet', sheet, on: true, allowed: ['formatCells'] } satisfies WorkbookEdit
const prepare = () => {
  const book = workbooks.create('Plan', options)
  done(
    book.edit([
      {
        edit: 'setCells',
        at: from,
        values: [
          [2, 5],
          [7, 10],
        ],
      },
      { edit: 'setStyle', range: from, numberFormat: '0.00' },
    ]),
  )
  return book
}
type Book = ReturnType<typeof prepare>
const read = (book: Book) => done(done(book.range(to)).read()).cells[0]?.[0]
const locked = (book: Book) => done(book.objects(to)).objects[0]?.cell?.protection?.locked
const xml = (book: Book) => OfficePackage.open(done(book.exportOffice()).bytes).text('xl/worksheets/sheet1.xml') ?? ''
function refused(book: Book, edit: WorkbookEdit) {
  const at = book.revision,
    before = xml(book)
  expect(book.edit([edit])).toHaveProperty('refused', 'not_allowed')
  expect(book.revision).toBe(at)
  expect(xml(book)).toBe(before)
}
it('S19 S18 refuses a visual paste into an unlocked input without formatting permission [cap:SH-07]', () => {
  const book = prepare()
  done(book.edit([{ ...rule, editable: 'Sheet1!A1:B1', allowed: [] }]))
  refused(book, format)
  done(book.edit([{ ...format, what: 'values' }]))
  expect(read(book)?.value).toBe(2)
  expect(read(book)?.shown).toBeUndefined()
  book.dispose()
})
it('S19 S18 allows a format paste on a locked result without copying the input lock [cap:SH-07]', () => {
  const book = prepare()
  done(book.edit([{ ...rule, editable: from }]))
  const result = book.edit([format])
  expect(isRefusal(result)).toBe(false)
  expect(locked(book)).toBe(true)
  expect(read(book)).toMatchObject({ value: 5, shown: '5.00' })
  refused(book, { ...format, what: 'values' })
  const copy = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Protected.xlsx', options))
  expect(read(copy)).toMatchObject({ value: 5, shown: '5.00' })
  expect(locked(copy)).toBe(true)
  refused(copy, { ...format, what: 'values' })
  copy.dispose()
  book.dispose()
})
it('S19 S18 retains the destination input exception when a locked format is pasted [cap:SH-07]', () => {
  const book = prepare()
  done(book.edit([{ ...rule, editable: to }, format]))
  expect(locked(book)).toBe(false)
  expect(read(book)).toMatchObject({ value: 5, shown: '5.00' })
  done(book.edit([{ ...format, what: 'values' }]))
  expect(read(book)).toMatchObject({ value: 2, shown: '2.00' })
  book.dispose()
})
it('S19 S18 forbids both copying and dropping merges even when the cell styles match [cap:SH-07]', () => {
  const book = prepare(),
    source = 'Sheet1!C1:D1',
    target = 'Sheet1!E1:F1'
  done(book.edit([{ edit: 'mergeCells', range: source, how: 'merge' }, rule]))
  refused(book, { ...format, from: source, to: target })
  refused(book, { ...format, from: target, to: source })
  expect(xml(book)).toContain('mergeCell ref="C1:D1"')
  book.dispose()
})
it('S19 S18 refuses to add or clear an input rule by copying over a protected range [cap:SH-07]', () => {
  const book = prepare(),
    source = 'Sheet1!A2',
    target = 'Sheet1!B2'
  done(
    book.edit([
      { edit: 'setInputRule', range: source, rule: { allow: 'wholeNumber', is: 'between', value: 1, and: 12 } },
      { ...rule, editable: 'Sheet1!A2:B2' },
    ]),
  )
  refused(book, { edit: 'copyCells', from: source, to: target })
  refused(book, { edit: 'copyCells', from: target, to: source })
  expect(xml(book)).toContain('sqref="A2"')
  book.dispose()
})
it('S19 S18 requires object permission for a note arriving with copied content [cap:SH-07]', () => {
  const book = prepare(),
    source = 'Sheet1!A2',
    target = 'Sheet1!B2'
  done(
    book.edit([
      { edit: 'setNote', cell: source, text: 'Review' },
      { ...rule, editable: 'Sheet1!A2:B2' },
    ]),
  )
  refused(book, { edit: 'copyCells', from: source, to: target })
  refused(book, { edit: 'copyCells', from: target, to: source })
  done(
    book.edit([
      { edit: 'protectSheet', sheet, on: false },
      { ...rule, allowed: ['objects'], editable: 'Sheet1!A2:B2' },
      { edit: 'copyCells', from: source, to: target },
    ]),
  )
  expect(done(book.objects(target)).objects[0]?.cell?.note).toBe('Review')
  book.dispose()
})
it('S19 S18 requires hyperlink permission for a link arriving with copied content [cap:SH-07]', () => {
  const book = prepare(),
    source = 'Sheet1!A2',
    target = 'Sheet1!B2'
  done(
    book.edit([
      { edit: 'setHyperlink', at: source, place: 'Sheet1!A1' },
      { ...rule, editable: 'Sheet1!A2:B2' },
    ]),
  )
  refused(book, { edit: 'copyCells', from: source, to: target })
  refused(book, { edit: 'copyCells', from: target, to: source })
  done(
    book.edit([
      { edit: 'protectSheet', sheet, on: false },
      { ...rule, allowed: ['insertHyperlinks', 'formatCells'], editable: 'Sheet1!A2:B2' },
      { edit: 'copyCells', from: source, to: target },
    ]),
  )
  expect(xml(book)).toMatch(/<hyperlink\b[^>]*\bref="B2"/)
  book.dispose()
})
it('S18 prevents visual styling from changing locks and formula hiding under protection [cap:SH-70]', () => {
  const book = prepare()
  done(book.edit([rule]))
  refused(book, { edit: 'setStyle', range: to, locked: false })
  refused(book, { edit: 'setStyle', range: to, hidden: true })
  done(book.edit([{ edit: 'setStyle', range: to, numberFormat: '0.00' }]))
  expect(locked(book)).toBe(true)
  done(
    book.edit([
      { edit: 'protectSheet', sheet, on: false },
      { edit: 'setStyle', range: to, locked: false, hidden: true },
      rule,
    ]),
  )
  expect(locked(book)).toBe(false)
  book.dispose()
})
