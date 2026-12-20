import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('N05 S10 recalculates Unicode through undo, redo and XLSX reopening [cap:FN-UNICHAR] [cap:FN-UNICODE]', () => {
  let count = 0
  const host = { context: () => ({ now: '2026-12-20T00:00:00.000Z', author: 'owner', ids: { next: () => 'unicode' + ++count }, linked: () => undefined, upload: () => undefined }) }
  const book = workbooks.create('Characters', host)
  const range = 'Sheet1!A1:C1'
  success(success(book.range(range)).set([[128640, '=UNICHAR(A1)', '=UNICODE(B1)']]))
  const values = () => success(success(book.range(range)).read()).cells[0]?.map((cell) => cell.value)
  expect(values()).toEqual([128640, '🚀', 128640])
  success(success(book.range('Sheet1!A1')).set([[20013]]))
  expect(values()).toEqual([20013, '中', 20013])
  success(book.undo())
  expect(values()).toEqual([128640, '🚀', 128640])
  success(book.redo())
  expect(values()).toEqual([20013, '中', 20013])
  const bytes = success(book.exportOffice()).bytes
  const xml = OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml')
  expect(xml).toContain('_xlfn.UNICHAR(A1)')
  expect(xml).toContain('_xlfn.UNICODE(B1)')
  const copy = success(workbooks.importOffice(bytes, 'Characters.xlsx', host))
  success(success(copy.range('Sheet1!A1')).set([[8364]]))
  expect(success(success(copy.range(range)).read()).cells[0]?.map((cell) => cell.value)).toEqual([8364, '€', 8364])
  copy.dispose()
  book.dispose()
})
