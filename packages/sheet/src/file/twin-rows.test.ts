import { expect, it } from 'vitest'
import { OfficePackage } from '@office/ooxml'
import { rowKey } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { cellAt, madeFile, opened, put, sameFile, valueAt, written } from './made-file.ts'
import { originalFile, readPackage } from './read-workbook.ts'

const file = madeFile({
  sheets: [
    {
      rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="str"><v>two</v></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>A2*2</f><v>6</v></c></row><row r="4"><c r="A4"><v>4</v></c><c r="C4"><v>5</v></c></row>',
    },
  ],
})
function readAgain(book: Workbook): Workbook {
  const original = book.keptPart(originalFile)
  if (original === undefined) throw new Error('The workbook has its original')
  return readPackage(OfficePackage.open(original), { title: 'Again', zone: 'UTC', known: book }).book
}
it('E07 reads the original again without a second copy of the rows that stand unchanged [cap:SH-73]', () => {
  const book = opened(file),
    again = readAgain(book),
    rowOf = (of: Workbook, row: number) => of.sheets[0]?.cellsIn(rowKey(row))
  expect([1, 4].map((row) => rowOf(again, row) === rowOf(book, row))).toEqual([true, true])
  expect(rowOf(again, 2)).not.toBe(rowOf(book, 2))
  expect([...(rowOf(again, 2)?.values() ?? [])]).toEqual([...(rowOf(opened(file), 2)?.values() ?? [])])
})
it('E07 keeps what the original says where a cell was changed, added or cleared [cap:SH-73]', () => {
  const book = opened(file)
  put(book, 'A1', { typed: 10 })
  put(book, 'D4', { typed: 'new' })
  put(book, 'A2', { typed: null })
  const again = readAgain(book)
  expect(['A1', 'B1', 'A2', 'A4', 'C4'].map((at) => valueAt(again, at))).toEqual([1, 'two', 3, 4, 5])
  expect(cellAt(again, 'D4')).toBeUndefined()
})
it('E07 changes a borrowed row only in the workbook that borrowed it [cap:SH-73]', () => {
  const book = opened(file),
    again = readAgain(book)
  put(again, 'A1', { typed: 99 })
  expect([valueAt(again, 'A1'), valueAt(again, 'B1'), valueAt(book, 'A1')]).toEqual([99, 'two', 1])
})
it('E07 gives the same bytes back when nothing was changed [cap:SH-73]', () => {
  const book = opened(file)
  expect(sameFile(written(book).bytes, file)).toBe(true)
})
