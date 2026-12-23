import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { changedPackage } from './changed-package.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
function withModule(link: string): Uint8Array {
  const book = workbooks.create('Plan', host)
  accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[21, '=A1*2']] }]))
  const bytes = accepted(book.exportOffice()).bytes
  book.dispose()
  return changedPackage(bytes, {
    'xl/workbook.xml': (text) =>
      text.replace('</sheets>', `<sheet name="Module" sheetId="99" r:id="${link}"/></sheets>`),
  })
}
it('F01 F05 opens a workbook with a module sheet from an old Excel and refuses one whose sheet lost its cells [cap:SH-73]', () => {
  const book = accepted(workbooks.importOffice(withModule(''), 'Plan.xlsx', host))
  expect(accepted(accepted(book.range('Sheet1!A1:B1')).read()).cells[0]?.map((cell) => cell.value)).toEqual([21, 42])
  accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[5]] }]))
  const again = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Plan.xlsx', host))
  expect(accepted(accepted(again.range('Sheet1!A1:B1')).read()).cells[0]?.map((cell) => cell.value)).toEqual([5, 10])
  expect(workbooks.importOffice(withModule('rId99'), 'Plan.xlsx', host)).toMatchObject({ refused: 'invalid' })
  book.dispose()
  again.dispose()
})
