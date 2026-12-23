import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { formulaAt, madeFile, opened, partIn, put, putFormula, reopened, valueAt } from './made-file.ts'
import { leaveAsOffice, type Left } from './office-file.ts'
import { readOds } from './read-ods.ts'
import { readXls } from './read-xls.ts'
import { readXlsb } from './read-xlsb.ts'
import { leaveAsOds } from './write-ods.ts'
import { leaveAsXls } from './write-xls.ts'
import { leaveAsXlsb } from './write-xlsb.ts'

const now = '2026-12-19T00:00:00Z',
  rows =
    '<row r="1"><c r="A1"><v>5</v></c><c r="B1" t="e"><f>ROUND(A1)</f><v>#VALUE!</v></c><c r="C1"><f>IFERROR(ABS(1,2),7)</f><v>7</v></c><c r="D1"><f>A1+1</f><v>6</v></c></row>',
  cells =
    'Excel cannot load the formula in Sheet1!B1, Sheet1!C1, because a function has the wrong number of arguments or a calculation where it needs cells, or a number is too large. This copy holds the last values instead.'
function taken(left: Left | Refusal): Left {
  if (isRefusal(left)) throw new Error(left.message)
  return left
}
const made = () => opened(madeFile({ sheets: [{ rows }] }))
const copies = (['full', 'clean', 'numbers'] as const).flatMap(
  (copy) =>
    [
      [copy, 'XLSX', () => leaveAsOffice(made(), copy, now), opened],
      [copy, 'XLSB', () => leaveAsXlsb(made(), copy), (bytes: Uint8Array) => readXlsb(bytes, 'Book').book],
      [copy, 'XLS', () => leaveAsXls(made(), copy), (bytes: Uint8Array) => readXls(bytes, 'Book').book],
      [copy, 'ODS', () => leaveAsOds(made(), copy), (bytes: Uint8Array) => readOds(bytes, 'Book').book],
    ] as const,
)
it.each(copies)(
  'F05 writes the last value of a formula that Excel cannot load and names its cell in a %s %s',
  (copy, _format, write, open) => {
    const left = taken(write()),
      book = open(left.bytes)
    expect(['A1', 'B1', 'C1', 'D1'].map((at) => valueAt(book, at))).toEqual([5, { error: '#VALUE!' }, 7, 6])
    expect(['B1', 'C1', 'D1'].map((at) => formulaAt(book, at))).toEqual([
      undefined,
      undefined,
      copy === 'numbers' ? undefined : 'A1+1',
    ])
    expect(left.notes).toContain(cells)
  },
)
it('F05 keeps the workbook itself as it was when a copy leaves formulas out [cap:SH-73]', () => {
  const book = made()
  taken(leaveAsOffice(book, 'full', now))
  expect([formulaAt(book, 'B1'), formulaAt(book, 'C1')]).toEqual(['ROUND(A1)', 'IFERROR(ABS(1,2),7)'])
})
it('F05 leaves out a number that is too large for a formula of Excel [cap:SH-73]', () => {
  const book = opened(madeFile({ sheets: [{ rows: '<row r="1"><c r="A1"><v>5</v></c></row>' }] }))
  putFormula(book, 'B1', '=A1*0+1E308/2', { state: 'calculated', value: 5e307 })
  putFormula(book, 'C1', '=9.99999999999999E+307/2', { state: 'calculated', value: 5e307 })
  const again = reopened(book)
  expect([formulaAt(again, 'B1'), valueAt(again, 'B1'), formulaAt(again, 'C1')]).toEqual([
    undefined,
    5e307,
    '9.99999999999999E+307/2',
  ])
})
it('F05 puts an error value where a name, a rule or a table holds a part that Excel cannot load, and keeps the rest and the lock [cap:SH-73]', () => {
  const bytes = madeFile({
    workbook: {
      before: '<workbookProtection lockStructure="1"/>',
      after:
        '<definedNames><definedName name="Rate">IF(Sheet1!$A$1&gt;0,ROUND(1.5),2)</definedName><definedName name="Good">ROUND(1.5,0)</definedName></definedNames>',
    },
    sheets: [
      {
        rows,
        after:
          '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>OR(ABS(),A1&gt;1)</formula></cfRule></conditionalFormatting>' +
          '<dataValidations count="1"><dataValidation type="custom" sqref="A1"><formula1>AND(A1&gt;0,LEN())</formula1></dataValidation></dataValidations>',
      },
    ],
  })
  const left = taken(leaveAsOffice(opened(bytes), 'full', now)),
    book = partIn(left.bytes, 'xl/workbook.xml'),
    sheet = partIn(left.bytes, 'xl/worksheets/sheet1.xml')
  expect(book).toContain('>IF(Sheet1!$A$1&gt;0,#VALUE!,2)<')
  expect(book).toContain('>ROUND(1.5,0)<')
  expect(book).toContain('lockStructure="1"')
  expect(sheet).toContain('<formula>OR(#VALUE!,A1&gt;1)</formula>')
  expect(sheet).toContain('<formula1>AND(A1&gt;0,#VALUE!)</formula1>')
  expect(left.notes).toEqual([
    cells,
    'Excel cannot load the formula of the name Rate, an input rule on Sheet1, a format rule on Sheet1, because a function has the wrong number of arguments or a calculation where it needs cells, or a number is too large. This copy holds an error value in place of that part.',
  ])
})
it('F05 gives a workbook back unchanged when Excel can load every formula [cap:SH-73]', () => {
  const bytes = madeFile({
    sheets: [{ rows: '<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>ROUND(A1,0)</f><v>5</v></c></row>' }],
  })
  const left = taken(leaveAsOffice(opened(bytes), 'full', now))
  expect(left.bytes).toBe(bytes)
  expect(left.notes).toBeUndefined()
})
it('F05 keeps the last value also after another cell was edited [cap:SH-73]', () => {
  const book = made()
  put(book, 'A1', { typed: 9 })
  expect([formulaAt(reopened(book), 'B1'), formulaAt(reopened(book), 'D1')]).toEqual([undefined, 'A1+1'])
})
