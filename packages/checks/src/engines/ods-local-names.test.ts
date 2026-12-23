import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { odsInput } from './ods-input.ts'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-23T12:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
const number = (n: number, formula?: string) =>
  `<table:table-cell office:value-type="float" office:value="${n}"${formula === undefined ? '' : ` table:formula="${formula}"`}/>`
const row = (...cells: readonly string[]) => `<table:table-row>${cells.join('')}</table:table-row>`

it('F11 N07 keeps the saved number where a name means something else on that sheet than in the workbook [cap:SH-74] [cap:SH-79]', () => {
  const named = (at: string) =>
    `<table:named-expressions><table:named-range table:name="Rate" table:base-cell-address="${at}" table:cell-range-address="${at}"/></table:named-expressions>`
  const tables = `<table:table table:name="Data">${row(number(3), number(9), number(9, 'of:=SUM($$Rate)'), number(9, 'of:=SUM(Rate)'))}${named('$Data.$B$1')}</table:table><table:table table:name="Other">${row(number(3, 'of:=SUM($$Rate)'))}</table:table>${named('$Data.$A$1')}`
  const book = value(workbooks.importOffice(odsInput({ tables }), 'Named.ods', host()))
  try {
    const cells = (place: string) =>
      value(value(book.range(place)).read())
        .cells.flat()
        .map((cell) => [cell.formula, cell.value])
    value(book.recalculate(true))
    expect(cells('Data!C1:D1')).toEqual([
      [undefined, 9],
      [undefined, 9],
    ])
    expect(cells('Other!A1')).toEqual([['=SUM(Rate)', 3]])
  } finally {
    book.dispose()
  }
})
