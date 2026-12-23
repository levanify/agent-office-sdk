import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { unpackFiles } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const range = 'Sheet1!A1:A5'
function deals() {
  const context = shelfContext(),
    host = { context: () => context },
    book = workbooks.create('Offers', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [['Price', '=SUBTOTAL(9,A2:A5)', '=SUBTOTAL(109,A2:A5)'], [2], [3], [5], [7]],
      },
    ]),
  )
  return { book, host }
}
const filter = {
  edit: 'setFilter',
  range,
  columns: [{ column: 'Price', conditions: [{ is: 'greaterThan', value: 4 }] }],
} satisfies WorkbookEdit
const clear = { ...filter, columns: null } satisfies WorkbookEdit
type Book = ReturnType<typeof workbooks.create>
function flags(book: Book) {
  const xml = new TextDecoder().decode(unpackFiles(accepted(book.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
  return [...xml.matchAll(/<row [^>]*r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
}
const totals = (book: Book) => accepted(accepted(book.range('Sheet1!B1:C1')).read()).cells[0]?.map((c) => c.value)
it('S13 S08 distinguishes manual and filtered rows in both subtotal modes and retains the overlap across XLSX [cap:SH-20] [cap:CMD-SPREADSHEET-SET-HIDDEN] [cap:CMD-SPREADSHEET-SET-FILTER]', () => {
  const { book, host } = deals()
  try {
    accepted(
      book.edit([
        { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
        { edit: 'setHidden', rows: 'Sheet1!4:4', hidden: true },
      ]),
    )
    expect(totals(book)).toEqual([17, 10])
    accepted(book.edit([filter]))
    expect(totals(book)).toEqual([12, 7])
    const again = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Offers.xlsx', host))
    try {
      for (const file of [book, again]) {
        expect(flags(file)).toEqual([2, 3, 4])
        accepted(file.edit([clear]))
        expect(flags(file)).toEqual([2, 4])
        expect(totals(file)).toEqual([17, 10])
        accepted(file.undo())
        expect(flags(file)).toEqual([2, 3, 4])
        expect(totals(file)).toEqual([12, 7])
        accepted(file.redo())
        expect(flags(file)).toEqual([2, 4])
      }
    } finally {
      again.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('S13 S08 showing a filtered row clears only the manual reason, with both edits undoable [cap:SH-20] [cap:CMD-SPREADSHEET-SET-HIDDEN] [cap:CMD-SPREADSHEET-SET-FILTER]', () => {
  const { book } = deals()
  try {
    accepted(book.edit([filter]))
    accepted(book.edit([{ edit: 'setHidden', rows: 'Sheet1!2:3', hidden: true }]))
    accepted(book.edit([{ edit: 'setHidden', rows: 'Sheet1!2:2', hidden: false }]))
    expect(flags(book)).toEqual([2, 3])
    expect(totals(book)).toEqual([12, 12])
    accepted(book.edit([clear]))
    expect(flags(book)).toEqual([3])
    expect(totals(book)).toEqual([17, 14])
    accepted(book.undo())
    accepted(book.undo())
    accepted(book.edit([clear]))
    expect(flags(book)).toEqual([2, 3])
  } finally {
    book.dispose()
  }
})
