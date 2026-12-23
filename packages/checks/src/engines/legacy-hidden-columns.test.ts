import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { attribute, child, childrenOf, OfficePackage, readXml } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { legacyFile, legacyStream, number, record, words } from './legacy-stream.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('F02 opens a sheet whose hidden columns run to the end of the older grid and no further [cap:SH-74]', () => {
  const host = { context: shelfContext },
    file = (last: number) =>
      legacyFile(
        legacyStream([{ name: 'Plan', records: [record(0x7d, words(254, last, 2304, 0, 1, 0)), number(0, 0, 5)] }]),
      ),
    book = accepted(workbooks.importOffice(file(256), 'Older.xls', host))
  expect(accepted(accepted(book.range('Plan!A1')).read()).cells[0]?.[0]?.value).toBe(5)
  const sheet = OfficePackage.open(accepted(book.exportOffice()).bytes).text('xl/worksheets/sheet1.xml'),
    columns = childrenOf(child(readXml(sheet ?? ''), 'cols'), 'col'),
    hidden = columns.filter((column) => attribute(column, 'hidden') === '1')
  expect(Math.min(...hidden.map((column) => Number(attribute(column, 'min'))))).toBe(255)
  expect(Math.max(...hidden.map((column) => Number(attribute(column, 'max'))))).toBe(256)
  expect(workbooks.importOffice(file(257), 'Older.xls', host)).toMatchObject({ refused: 'invalid' })
  book.dispose()
})
