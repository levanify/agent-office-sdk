import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { workbooks, type WorkbookEdit } from '../public.ts'
import { madeFile } from './made-file.ts'

const host = { context: shelfContext }
const spill = `<row r="1"><c r="A1"><v>12</v></c><c r="B1" cm="1"><f t="array" aca="1" ref="B1:B3" ca="1">_xlfn.SEQUENCE(3)</f><v>1</v></c></row><row r="2"><c r="B2"><f ca="1"/><v>2</v></c></row><row r="3"><c r="B3"><f ca="1"></f><v>3</v></c></row>`
const shifts: readonly (readonly [WorkbookEdit, string])[] = [
  [{ edit: 'insertRows', before: 'Data!1', count: 1 }, 'Data!B2:B4'],
  [{ edit: 'insertColumns', before: 'Data!A', count: 1 }, 'Data!C1:C3'],
  [{ edit: 'renameSheet', sheet: 'Data', name: 'Facts' }, 'Facts!B1:B3'],
]
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
it.each(shifts)('S04 allows %j beside the empty formulas that Excel writes in the cells of a spill', (shift, list) => {
  const imported = done(
      workbooks.importOffice(madeFile({ sheets: [{ name: 'Data', rows: spill }] }), 'Review.xlsx', host),
    ),
    book = workbooks.open(done(imported.save()), host)
  done(book.edit([shift]))
  expect(done(done(book.range(list)).read()).cells.map(([cell]) => cell?.value)).toEqual([1, 2, 3])
})
