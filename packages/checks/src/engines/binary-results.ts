import { isRefusal, type Refusal } from '@office/core'
import { attribute, child, childrenOf, OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
export function binaryResults(bytes: Uint8Array) {
  let count = 0
  const host = {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
  const book = value(workbooks.importOffice(bytes, 'Download.xlsb', host))
  try {
    const cells = value(value(book.range('Sheet1!A1:C1')).read()).cells[0] ?? []
    const pkg = OfficePackage.open(value(book.exportOffice()).bytes)
    const sheets = childrenOf(child(pkg.xml('xl/workbook.xml'), 'sheets'), 'sheet').map((s) => attribute(s, 'name'))
    return { values: cells.map((c) => c.value), formulas: cells.filter((c) => c.formula !== undefined).length, sheets }
  } finally {
    book.dispose()
  }
}
