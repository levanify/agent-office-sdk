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

it('F11 N07 keeps formulas with a name live when Excel writes the name with two dollar signs [cap:SH-74] [cap:SH-79]', () => {
  const tables = `<table:table table:name="Totals">${row(
    number(8, 'of:=SUM($$Ships)'),
    number(24, 'of:=SUM($$Ships)*ROUND($$Rate;0)'),
    number(8, 'of:=SUM(Ships)'),
    number(7, 'of:=SUM($$Unknown)'),
  )}</table:table><table:table table:name="Data">${row(number(3))}${row(number(5))}</table:table><table:named-expressions><table:named-range table:name="Ships" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$1:.$A$2"/><table:named-range table:name="Rate" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$1"/></table:named-expressions>`
  const book = value(workbooks.importOffice(odsInput({ tables }), 'Named.ods', host()))
  try {
    const formulas = () =>
      value(value(book.range('Totals!A1:D1')).read())
        .cells.flat()
        .map((cell) => cell.formula)
    expect(formulas()).toEqual(['=SUM(Ships)', '=SUM(Ships)*ROUND(Rate,0)', '=SUM(Ships)', undefined])
    value(value(book.range('Data!A2')).set([[7]]))
    expect(
      value(value(book.range('Totals!A1:D1')).read())
        .cells.flat()
        .map((cell) => cell.value),
    ).toEqual([10, 30, 10, 7])
  } finally {
    book.dispose()
  }
})
