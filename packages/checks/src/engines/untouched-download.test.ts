import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { changedPackage, partOf } from './changed-package.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext },
  sheet = 'xl/worksheets/sheet1.xml',
  pane =
    '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews>',
  folded =
    '<cols><col min="2" max="3" width="9.5703125" hidden="1" customWidth="1" outlineLevel="1"/><col min="4" max="4" width="9.140625" collapsed="1"/></cols>'
type Book = ReturnType<typeof workbooks.create>
const leaves = (book: Book): Uint8Array => accepted(book.exportOffice()).bytes
function uploaded(change: (xml: string) => string): Uint8Array {
  const book = workbooks.create('Plan', host)
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2], [3], [4], [5]] },
      { edit: 'setCells', at: 'Sheet1!B1', values: [['=SUM(A1:A5)']] },
      { edit: 'setHidden', rows: 'Sheet1!3:3', hidden: true },
    ]),
  )
  const bytes = changedPackage(leaves(book), { [sheet]: change })
  book.dispose()
  return bytes
}
function versions(bytes: Uint8Array): readonly Book[] {
  const live = accepted(workbooks.importOffice(bytes, 'Plan.xlsx', host))
  return [live, workbooks.open(accepted(live.save()), host)]
}

it('F05 returns an untouched workbook with a hidden row under its frozen pane byte for byte [cap:SH-73]', () => {
  const bytes = uploaded((xml) => xml.replace(/<sheetViews>.*<\/sheetViews>/, pane)),
    before = partOf(bytes, sheet)
  for (const book of versions(bytes)) {
    expect(partOf(leaves(book), sheet)).toBe(before)
    expect(Buffer.compare(leaves(book), bytes)).toBe(0)
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[10]] }]))
    expect(partOf(leaves(book), sheet)).toContain(pane)
    expect(partOf(leaves(book), sheet)).toContain('<v>24</v>')
    accepted(book.undo())
    expect(partOf(leaves(book), sheet)).toBe(before)
    accepted(book.edit([{ edit: 'setHidden', rows: 'Sheet1!4:4', hidden: true }]))
    expect(partOf(leaves(book), sheet)).toContain('topLeftCell="A5"')
    book.dispose()
  }
})
it('F05 returns an untouched workbook with a closed column group byte for byte after storage [cap:SH-73]', () => {
  const bytes = uploaded((xml) => xml.replace('<sheetData>', folded + '<sheetData>'))
  for (const book of versions(bytes)) {
    expect(partOf(leaves(book), sheet)).toBe(partOf(bytes, sheet))
    expect(Buffer.compare(leaves(book), bytes)).toBe(0)
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[10]] }]))
    expect(partOf(leaves(book), sheet)).toContain(folded)
    book.dispose()
  }
})
