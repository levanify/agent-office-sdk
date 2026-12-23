import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { asExcelLoads, excelLoadsCount, whyExcelCannotLoad } from './excel-loads.ts'
import { readFormula, writeFormula } from './formula-text.ts'
import { functionNamed } from './function-list.ts'
import { loadedByExcel } from './loaded-by-excel.data.ts'
import { writtenWorkbook } from './written-workbook.ts'

const book = writtenWorkbook({ sheets: { Plan: { A1: 1 } } }),
  [sheet] = book.sheets
function read(text: string) {
  if (sheet === undefined) throw new Error('There is no sheet')
  const where = { book, sheet },
    formula = readFormula(text, where)
  if (isRefusal(formula)) throw new Error(formula.message)
  return { formula, where }
}
const why = (text: string): string | undefined => whyExcelCannotLoad(read(text).formula)
const repaired = (text: string): string => {
  const { formula, where } = read(text)
  return writeFormula(asExcelLoads(formula), where)
}

it('N05 agrees with Excel about every argument count that Excel was asked to load [cap:SH-73]', () => {
  const unlike = Object.entries(loadedByExcel).flatMap(([name, [tested, loads]]) => {
    const wanted = new Set(loads.split(' ').map(Number)),
      asked = [
        ...Array.from({ length: tested + 1 }, (_, i) => i),
        ...(functionNamed(name)?.most === 255 ? [253, 254, 255, 256] : []),
      ]
    return asked.filter((count) => excelLoadsCount(name, count) !== wanted.has(count)).map((c) => `${name} ${c}`)
  })
  expect(Object.keys(loadedByExcel)).toHaveLength(481)
  expect(unlike).toEqual(['AVERAGE.WEIGHTED 255', 'AVERAGE.WEIGHTED 256', 'FLATTEN 255', 'FLATTEN 256'])
})
it.each([
  ['=ROUND(A1)', 'ROUND takes 2 arguments, this has 1'],
  ['=1+IFERROR(ABS(), 2)', 'ABS takes 1 argument, this has 0'],
  ['=ABS( )', 'ABS takes 1 argument, this has 0'],
  ['=PI(1)', 'PI takes 0 arguments, this has 1'],
  ['=IF(A1)', 'IF takes 2 or 3 arguments, this has 1'],
  ['=VLOOKUP(1)', 'VLOOKUP takes 3 or 4 arguments, this has 1'],
  ['=SUM()', 'SUM takes 1 to 255 arguments, this has 0'],
  ['=CONCAT()', 'CONCAT takes 1 to 254 arguments, this has 0'],
  ['=SUMIFS(A1,A1,A1,A1)', 'SUMIFS takes 3 arguments and then 2 more at a time, this has 4'],
  ['=SORTBY(A1:A2,A1:A2,1,A1:A2)', 'SORTBY takes 2, or 3 arguments and then 2 more at a time, this has 4'],
  ['=A1*1E308', 'Excel takes no number above 9.99999999999999e+307 or below 2.2250738585072e-308 in a formula'],
  ['=1E-320/2', 'Excel takes no number above 9.99999999999999e+307 or below 2.2250738585072e-308 in a formula'],
  ['=LET(a,1)+LET(a)', 'LET takes 2 to 254 arguments, this has 1'],
  ['=LAMBDA()()', 'LAMBDA takes 1 to 254 arguments, this has 0'],
])('N05 says why Excel cannot load %s [cap:SH-73]', (text, words) => {
  expect(why(text)).toBe(words)
})
it.each([
  '=ROUND(A1,)',
  '=SUM({1,2;3,4})',
  '=ABS((A1,A1))',
  '=ABS(MAX(1,2,3))',
  '=RAND()',
  '=TEXT(A1,"ROUND(1)")',
  '=NOFUNCTION(1,2,3)',
  '=LET(a,1,a)',
  '=LET(a,1)',
  '=LAMBDA(1)()',
  '=0.000/2',
  '=A1*9.9999999999999999E+307',
  '=ISBETWEEN(1)',
  '=A1*9.99999999999999E+307',
])('N05 leaves %s alone, which Excel can load [cap:SH-73]', (text) => {
  expect(why(text)).toBeUndefined()
  expect(repaired(text)).toBe(text.slice(1))
})
it('N05 puts the error of a call in the place of only that call [cap:SH-73]', () => {
  expect(repaired('=IF(A1>0,ROUND(A1),ABS(1,ABS()))+2')).toBe('IF(A1>0,#VALUE!,#VALUE!)+2')
  expect(repaired('=1E309+A1')).toBe('#NUM!+A1')
})
