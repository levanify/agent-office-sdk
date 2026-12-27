import { expect, it } from 'vitest'
import type { Workbook } from '../model/open-workbook.ts'
import { madeMacros } from './made-macros.ts'
import { formulaAt, madeFile, opened, partIn, putFormula, valueAt, written } from './made-file.ts'

const missing = { error: '#N/A' }
const old = (lastKnown: number) => ({ state: 'out_of_date', lastKnown }) as const
const current = (value: number) => ({ state: 'calculated', value }) as const
function withLostLink(link: ReturnType<typeof old> | ReturnType<typeof current>): Workbook {
  const book = opened(madeFile({ sheets: [{ rows: '<row r="1"><c r="A1"><v>3</v></c></row>' }] }))
  putFormula(book, 'B1', '=[1]Plan!B2*A1', link)
  putFormula(book, 'B2', '=IFERROR(B1,0)', link)
  putFormula(book, 'B3', '=B1+1', link)
  putFormula(book, 'C1', '=A1*2', old(4))
  putFormula(book, 'C2', '=IFERROR(C1,0)', old(4))
  return book
}
const formulas = (book: Workbook): readonly (string | undefined)[] =>
  ['B1', 'B2', 'B3', 'C1', 'C2'].map((at) => formulaAt(book, at))

it('F11 keeps the formulas that never read the missing workbook, and lets Excel calculate them [cap:SH-73]', () => {
  const { bytes, notCurrent } = written(withLostLink(current(21))),
    book = opened(bytes)
  expect(formulas(book)).toEqual([undefined, 'IFERROR(B1,0)', 'B1+1', 'A1*2', 'IFERROR(C1,0)'])
  expect([valueAt(book, 'B1'), valueAt(book, 'C1'), valueAt(book, 'C2')]).toEqual([21, missing, missing])
  expect(notCurrent.filter((one) => one.formulaRemoved)).toEqual([])
  expect(partIn(bytes, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"')
})
it('F11 leaves out a formula that would hide the missing number of a lost link, and no other [cap:SH-73]', () => {
  const { bytes, notCurrent } = written(withLostLink(old(21))),
    book = opened(bytes)
  expect(formulas(book)).toEqual([undefined, undefined, 'B1+1', 'A1*2', 'IFERROR(C1,0)'])
  expect(['B1', 'B2', 'B3', 'C1', 'C2'].map((at) => valueAt(book, at))).toEqual(
    Array.from({ length: 5 }, () => missing),
  )
  expect(notCurrent.filter((one) => one.formulaRemoved).map((one) => one.place)).toEqual(['Sheet1!B1', 'Sheet1!B2'])
})
it('F11 still leaves out every formula that could hide a number that only an add-in can give [cap:SH-73]', () => {
  const book = withLostLink(current(21))
  putFormula(book, 'D1', '=PRICEOF("price",A1)', old(50))
  const { bytes } = written(book)
  expect(formulaAt(opened(bytes), 'C2')).toBeUndefined()
  expect(partIn(bytes, 'xl/workbook.xml')).not.toContain('fullCalcOnLoad')
})
it('F11 keeps a formula that uses a function of its own macros, and only in the copy that holds the macros [cap:SH-73]', () => {
  const book = opened(
    madeFile({
      sheets: [{ rows: '<row r="1"><c r="A1"><v>3</v></c></row>' }],
      workbook: {
        type: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
        relations:
          '<Relationship Id="m" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
      },
      parts: {
        'xl/vbaProject.bin': madeMacros({
          Rounding: 'Public Function RoundTo(x As Double) As Double\n  RoundTo = x\nEnd Function',
        }),
      },
    }),
  )
  putFormula(book, 'B1', '=IF(A1>0,ROUNDTO(A1),0)', old(3))
  const own = written(book)
  expect(formulaAt(opened(own.bytes), 'B1')).toBe('IF(A1>0,ROUNDTO(A1),0)')
  expect(own.notCurrent.filter((one) => one.formulaRemoved)).toEqual([])
  putFormula(book, 'B2', '=IFERROR(PRICEOF(A1),0)', old(3))
  const mixed = written(book)
  expect(mixed.notCurrent.filter((one) => one.formulaRemoved).map((one) => one.place)).toContain('Sheet1!B2')
  expect(mixed.notes?.some((note) => note.includes('Sheet1!B2'))).toBe(true)
})
