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
function frozen() {
  const book = workbooks.create('Panes', options)
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Header']] },
      { edit: 'setCells', at: 'Sheet1!E5', values: [['Detail']] },
      { edit: 'setSheetView', sheet: 'Sheet1', frozenRows: 2, frozenColumns: 2 },
    ]),
  )
  return book
}
const file = 'xl/worksheets/sheet1.xml'
const packageOf = (book: ReturnType<typeof frozen>) => OfficePackage.open(accepted(book.exportOffice()).bytes)
function pane(book: ReturnType<typeof frozen>) {
  const xml = packageOf(book).text(file) ?? ''
  const tag = /<pane\b[^>]*>/.exec(xml)?.[0] ?? ''
  return [
    Number(/ySplit="(\d+)"/.exec(tag)?.[1]),
    Number(/xSplit="(\d+)"/.exec(tag)?.[1]),
    /topLeftCell="([^"]+)"/.exec(tag)?.[1],
  ]
}
it('S08 adjusts the first visible pane after inserting above hidden rows and columns and reopening [cap:SH-05]', () => {
  const book = frozen()
  expect(pane(book)).toEqual([2, 2, 'C3'])
  accepted(
    book.edit([
      { edit: 'setHidden', rows: 'Sheet1!3:4', hidden: true },
      { edit: 'setHidden', columns: 'Sheet1!C:D', hidden: true },
      { edit: 'insertRows', before: 'Sheet1!2', count: 1 },
      { edit: 'insertColumns', before: 'Sheet1!B:B', count: 1 },
    ]),
  )
  expect(pane(book)).toEqual([3, 3, 'F6'])
  accepted(book.undo())
  expect(pane(book)).toEqual([2, 2, 'C3'])
  accepted(book.redo())
  const reopened = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Headers.xlsx', options))
  expect(pane(reopened)).toEqual([3, 3, 'F6'])
  expect(accepted(accepted(reopened.range('Sheet1!F6')).read()).cells).toMatchObject([[{ value: 'Detail' }]])
  accepted(
    reopened.edit([
      { edit: 'setHidden', rows: 'Sheet1!4:4', hidden: false },
      { edit: 'setHidden', columns: 'Sheet1!D:D', hidden: false },
    ]),
  )
  expect(pane(reopened)).toEqual([3, 3, 'D4'])
  accepted(reopened.undo())
  expect(pane(reopened)).toEqual([3, 3, 'F6'])
  reopened.dispose()
  book.dispose()
})
it('S08 preserves a manually scrolled pane until its own first row and column become hidden [cap:SH-05]', () => {
  const book = frozen(),
    edited = packageOf(book)
  const content = edited.text(file) ?? ''
  expect(content).toContain('topLeftCell="C3"')
  edited.setBytes(file, new TextEncoder().encode(content.replace('topLeftCell="C3"', 'topLeftCell="J20"')))
  const imported = accepted(workbooks.importOffice(edited.save(), 'Scrolled.xlsx', options))
  accepted(
    imported.edit([
      { edit: 'setHidden', rows: 'Sheet1!3:4', hidden: true },
      { edit: 'setHidden', columns: 'Sheet1!C:D', hidden: true },
    ]),
  )
  expect(pane(imported)).toEqual([2, 2, 'J20'])
  accepted(
    imported.edit([
      { edit: 'setHidden', rows: 'Sheet1!20:20', hidden: true },
      { edit: 'setHidden', columns: 'Sheet1!J:J', hidden: true },
    ]),
  )
  expect(pane(imported)).toEqual([2, 2, 'K21'])
  accepted(imported.undo())
  expect(pane(imported)).toEqual([2, 2, 'J20'])
  imported.dispose()
  book.dispose()
})
