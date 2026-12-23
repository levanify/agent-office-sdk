import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { formulaAt, madeFile, opened, partIn, putFormula, valueAt } from './made-file.ts'
import { leaveAsOffice, type Left } from './office-file.ts'
import { readOds } from './read-ods.ts'
import { readXls } from './read-xls.ts'
import { readXlsb } from './read-xlsb.ts'
import { leaveAsOds } from './write-ods.ts'
import { leaveAsXls } from './write-xls.ts'
import { leaveAsXlsb } from './write-xlsb.ts'

const refusedByExcel = [
  'COUNTBLANK(#N/A)',
  'COUNTIF(,1)',
  'OFFSET(,1,1)',
  'RANK(1,,0)',
  'SUMIF(B1:B6,8,)',
  'SUBTOTAL(9,B1:B6,)',
  'COUNTBLANK(TRUE)',
  'COUNTBLANK(B1:B6%)',
  'COUNTBLANK(-B1:B6)',
  'COUNTBLANK((B1:B6*1))',
  'COUNTBLANK((5))',
  'COUNTBLANK(+INDEX(B1:B6,1))',
  'COUNTIF({1,2},1)',
  'COUNTIF(ABS(B1:B6),1)',
  'COUNTIF(B1:B6=8,TRUE)',
  'COUNTIFS(B1:B6,8,B1:B6&"",8)',
  'SUMIF(B1:B6*1,8)',
  'SUMIF(B1:B6,8,C1:C6*1)',
  'SUMIFS(UNIQUE(B1:B6),A1:A6,"x")',
  'SUMIFS(C1:C6,B1:B6,8,TRANSPOSE(B1:B6),8)',
  'AVERAGEIF(B1:B6,8,SORT(B1:B6))',
  'AVERAGEIFS(B1:B6*1,A1:A6,"x")',
  'MAXIFS(B1:B6,FILTER(B1:B6,B1:B6>8),8)',
  'MINIFS(SEQUENCE(3),A1:A6,"x")',
  'RANK(2,C1:C6*1)',
  'RANK.EQ(2,ABS(C1:C6))',
  'RANK.AVG(2,C1:C6*1,1)',
  'RANK(1,(B1:B2,5))',
  'SUBTOTAL(9,B1:B6*1)',
  'AGGREGATE(9,4,B1:B6,C1:C6,B1:B6*1)',
  'ROW(5)',
  'COLUMN(B1:B6*1)',
  'AREAS(B1:B6*1)',
  'OFFSET(B1&"",1,1)',
  'CELL("row",B1*1)',
  'ISFORMULA(B1*1)',
  'FORMULATEXT("x")',
  'DSUM(B1:B6*1,1,D1:D6)',
  'DGET(ABS(B1:B6),1,D1:D6)',
  'SUM(5:B6)',
  'SUM(B1:ABS(B2))',
  'SUM((B1*1):B6)',
  'SUM((B1:B6*1) B2)',
  'SUM((B1,5))',
  'SUM(ABS(B1)#)',
]
const takenByExcel = [
  'COUNTBLANK(#REF!)',
  'COUNTBLANK((#REF!))',
  'ROW()',
  'COUNTBLANK(((B1:B6)))',
  'COUNTBLANK((B1:B6,C1:C6))',
  'COUNTBLANK(IF(1,B1:B6*1))',
  'COUNTBLANK(CHOOSE(1,5))',
  'COUNTBLANK(SWITCH(1,1,B1:B6))',
  'COUNTBLANK(XLOOKUP(E2,E1:E4,F1:F4))',
  'COUNTBLANK(TAKE(B1:B6,2))',
  'COUNTBLANK(LET(q,B1:B6*1,q))',
  'LET(q,5,ROW(q))',
  'LAMBDA(q,COUNTBLANK(q))(B1:B6*1)',
  'BYROW(B1:C6*1,LAMBDA(r,COUNTBLANK(r)))',
  'COUNTBLANK(@ABS(B1:B6))',
  'COUNTBLANK(K1#)',
  'COUNTBLANK(B1:B6 B2:C3)',
  'SUM(IF(1,B1):B6)',
  'SUM((B1):(B6))',
  'RANK(1,(B1:B2,B4:B5))',
  'AGGREGATE(9,4,B1:B6*1)',
  'AGGREGATE(14,4,B1:B6*1,1)',
  'ROWS(B1:B6*1)',
  'SUMPRODUCT(B1:B6*1)',
]
const now = '2026-12-23T00:00:00Z',
  source = madeFile({ sheets: [{ rows: '<row r="1"><c r="A1"><v>5</v></c></row>' }] }),
  left = (formula: string) => {
    const book = opened(source)
    putFormula(book, 'J1', `=${formula}`, { state: 'calculated', value: 7 })
    putFormula(book, 'J2', '=A1+1', { state: 'calculated', value: 6 })
    return book
  }
function taken(result: Left | Refusal): Left {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
it.each(refusedByExcel)('F05 writes the value of =%s, which Excel would have to repair', (formula) => {
  const copy = taken(leaveAsOffice(left(formula), 'full', now)),
    book = opened(copy.bytes)
  expect([formulaAt(book, 'J1'), valueAt(book, 'J1'), formulaAt(book, 'J2')]).toEqual([undefined, 7, 'A1+1'])
  expect(copy.notes?.join(' ') ?? '').toContain('Excel cannot load the formula in Sheet1!J1')
})
it.each(takenByExcel)('F05 keeps =%s live, which Excel loads', (formula) => {
  const copy = taken(leaveAsOffice(left(formula), 'full', now))
  expect(partIn(copy.bytes, 'xl/worksheets/sheet1.xml')).toMatch(/<c r="J1"[^>]*><f/)
  expect(copy.notes?.join(' ') ?? '').not.toContain('Excel cannot load')
})
it.each([
  ['XLSB', leaveAsXlsb, (bytes: Uint8Array) => readXlsb(bytes, 'Book').book],
  ['XLS', leaveAsXls, (bytes: Uint8Array) => readXls(bytes, 'Book').book],
  ['ODS', leaveAsOds, (bytes: Uint8Array) => readOds(bytes, 'Book').book],
] as const)('F05 writes such a value in %s too and names the cell and the reason', (_format, leave, open) => {
  const copy = taken(leave(left('RANK(2,C1:C6*1)'), 'full')),
    book = open(copy.bytes)
  expect([formulaAt(book, 'J1'), valueAt(book, 'J1')]).toEqual([undefined, 7])
  expect(copy.notes).toContain(
    'Excel cannot load the formula in Sheet1!J1, because a function has the wrong number of arguments or a calculation where it needs cells, or a number is too large. This copy holds the last values instead.',
  )
})
it('F05 writes values only for the formulas that Excel would have to repair, and keeps the others live [cap:SH-73]', () => {
  const isLive = (formula: string): boolean => {
    const copy = taken(leaveAsOffice(left(formula), 'full', now))
    return /<c r="J1"[^>]*><f/.test(partIn(copy.bytes, 'xl/worksheets/sheet1.xml'))
  }
  expect(refusedByExcel.filter(isLive)).toEqual([])
  expect(takenByExcel.filter((formula) => !isLive(formula))).toEqual([])
})
