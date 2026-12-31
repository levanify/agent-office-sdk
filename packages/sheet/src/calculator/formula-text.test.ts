import { Schema } from 'effect'
import { UserText, isRefusal } from '@office/core'
import { describe, expect, it } from 'vitest'
import type { Formula } from '../model/cell.ts'
import { columnKey, rowKey, TableId } from '../model/ids.ts'
import { fileFormula, loadFormula, moveFormula, readFormula, storeFormula, writeFormula } from './formula-text.ts'
import { writtenWorkbook } from './written-workbook.ts'

const book = writtenWorkbook({ sheets: { Main: {}, 'Two words': {}, Third: {}, "It's": {} } }),
  [main, two] = book.sheets
if (main === undefined || two === undefined) throw new Error('The workbook has four sheets')
const name = (text: string): UserText => Schema.decodeUnknownSync(UserText)(text)
book.putPart(main.id, 'tables', [
  {
    id: Schema.decodeUnknownSync(TableId)('b_1'),
    name: name('Sales'),
    area: { fromRow: rowKey(1), fromColumn: columnKey(1), toRow: rowKey(5), toColumn: columnKey(3) },
    headings: true,
    totals: false,
    columns: [
      { column: columnKey(1), name: name('Region') },
      { column: columnKey(2), name: name('Net [x]') },
      { column: columnKey(3), name: name('Tax') },
    ],
    firstColumn: false,
    lastColumn: false,
    rowStripes: false,
    columnStripes: false,
  },
])
const where = { book, sheet: main, row: 3, column: 2 },
  outside = { book, sheet: main }
function read(text: string): Formula {
  const formula = readFormula(text, where)
  if (isRefusal(formula)) throw new Error(formula.message)
  return formula
}
describe('formulas as text', () => {
  it.each([
    ['=sum(a1:b$2)', 'SUM(A1:B$2)'],
    ['=$b$3:a1', 'A1:$B$3'],
    ['=$C:a', 'A:$C'],
    ['=3:$1', '$1:3'],
    ['=A1:A1048576', 'A:A'],
    ['=B2:XFD3', 'B2:XFD3'],
    ["='Two words'!A1+third!b2", "'Two words'!A1+Third!B2"],
    ["='It''s'!A1", "'It''s'!A1"],
    ['=SUM(Main:Third!A1)', 'SUM(Main:Third!A1)'],
    ["=SUM('Main:Two words'!A1:A2)", "SUM('Main:Two words'!A1:A2)"],
    ['=[1]Sheet1!A1*2', '[1]Sheet1!A1*2'],
    ["='[1]My sheet'!$A$1", "'[1]My sheet'!$A$1"],
    ['=[1]!Rate', '[1]!Rate'],
    ['=Later!A1', 'Later!A1'],
    ['=A1:A3 A2:C2', 'A1:A3 A2:C2'],
    ['=SUM((A1,B2))', 'SUM((A1,B2))'],
    ['= A1 + B1 ', ' A1 + B1 '],
    ['=-A1%^2', '-A1%^2'],
    ['=A1#', 'A1#'],
    ['=SUM(_xlfn.ANCHORARRAY(A1))', 'SUM(A1#)'],
    ['=_xlfn.SINGLE(A1:A3)', '@A1:A3'],
    ['=_xlfn.SINGLE(A1:A3+1)*2', '@(A1:A3+1)*2'],
    ['=_xlfn.XLOOKUP(1,A:A,B:B)', 'XLOOKUP(1,A:A,B:B)'],
    ['=_xlfn._xlws.SORT(A1:A3)', 'SORT(A1:A3)'],
    ['=_xlfn.LET(_xlpm.x,1,_xlpm.x+1)', 'LET(x,1,x+1)'],
    ['={1,-2;"a""b",TRUE}', '{1,-2;"a""b",TRUE}'],
    ['=true', 'TRUE'],
    ['="=A1 `x`"&""', '"=A1 `x`"&""'],
    ['=#REF!+Third!#REF!+#REF!A1', '#REF!+#REF!+#REF!'],
    ['=#N/A', '#N/A'],
    ['=1.5e3+.5', '1.5e3+.5'],
    ['=LOG10(100)', 'LOG10(100)'],
    ['=my_name+tax2020x', 'my_name+tax2020x'],
    ['=ABC12345678', 'ABC12345678'],
    ['=_xll.FDS(A1,"P")', '_xll.FDS(A1,"P")'],
    ['=__xludf.DUMMYFUNCTION("X")', '__xludf.DUMMYFUNCTION("X")'],
    ['=IF(A1,,2)', 'IF(A1,,2)'],
    ['=A1:INDEX(B:B,3)', 'A1:INDEX(B:B,3)'],
    ['=LAMBDA(x,x*2)(3)', 'LAMBDA(x,x*2)(3)'],
    ['=_xlfn.FUTURE(1)', '_xlfn.FUTURE(1)'],
    ['=[@Tax]', '[@Tax]'],
    ["=[@[Net '[x']]]", "[@[Net '[x']]]"],
    ['=SUM(Sales[Tax])', 'SUM([Tax])'],
    ['=Sales[[#This Row],[Tax]]', '[@Tax]'],
    ["=Sales[[#Headers],[#Data],[Region]:[Net '[x']]]", "[[#Headers],[#Data],[Region]:[Net '[x']]]"],
    ['=Sales[#Totals]', '[#Totals]'],
  ])('N01 reads %s and shows it as Excel does', (typed, shown) => {
    const formula = read(typed)
    expect(writeFormula(formula, where)).toBe(shown)
    expect(loadFormula(storeFormula(formula))).toEqual(formula)
    expect(read(writeFormula(formula, where)).parts).toEqual(formula.parts)
    expect(read(fileFormula({ ...formula, kind: 'dynamic' }, where)).parts).toEqual(formula.parts)
  })
  it.each([
    ['XLOOKUP(1,A1:A2,B1:B2)', '_xlfn.XLOOKUP(1,A1:A2,B1:B2)'],
    ['FILTER(A1:A2,B1:B2)', '_xlfn._xlws.FILTER(A1:A2,B1:B2)'],
    ['SUM(A1#)', 'SUM(_xlfn.ANCHORARRAY(A1))'],
    ['LET(x,2,y,x*2,x+y)', '_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x*2,_xlpm.x+_xlpm.y)'],
    [
      'MAP(A1:A2,LAMBDA(x,LET(y,x,y*x)))',
      '_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.x,_xlfn.LET(_xlpm.y,_xlpm.x,_xlpm.y*_xlpm.x)))',
    ],
    ['A1:A3*@B1:B3', 'A1:A3*_xlfn.SINGLE(B1:B3)'],
    ['Sales[@Tax]', 'Sales[[#This Row],[Tax]]'],
  ])('F02 writes %s into a file as Excel stores it', (typed, stored) => {
    expect(fileFormula(read(typed), outside)).toBe(stored)
  })
  it.each([
    '=',
    '=1+',
    '=SUM(A1',
    '=A1)',
    '=(',
    '="a',
    '=Third!',
    '={1,2;3}',
    '={A1}',
    '=XFE1:XFE2',
    '=A0:A2',
    '=1 2',
    '=SUM(1 2)',
    `=${'('.repeat(3)}`,
    `=${'ABS('.repeat(65)}1${')'.repeat(65)}`,
    '=Sales[[Tax]',
    '=[1]Sheet1!',
  ])('N01 refuses %s', (typed) => {
    expect(isRefusal(readFormula(typed, where))).toBe(true)
  })
  it('S07 shifts what is not fixed when a formula is copied, and gives #REF! outside the sheet', () => {
    const copied = (text: string, rows: number, columns: number): string =>
      writeFormula(moveFormula(read(text), { rows, columns }, { book, from: main, to: main }), outside)
    expect(copied('=A1+$A1+A$1+$A$1', 2, 1)).toBe('B3+$A3+B$1+$A$1')
    expect(copied('=SUM(B5:B$2)', 2, 0)).toBe('SUM(B$2:B7)')
    expect(copied('=SUM(B1:B$2)', 4, 0)).toBe('SUM(B$2:B5)')
    expect(copied('=A2+1', -2, 0)).toBe('#REF!+1')
    expect(copied('=SUM(A:B,$C:C,4:$5)', 1, 1)).toBe('SUM(B:C,$C:D,5:$5)')
    expect(copied("='Two words'!A1", 1, 1)).toBe("'Two words'!B2")
  })
  it('S04 keeps meaning the same cell when rows are added above it, and says #REF! when it is gone', () => {
    const changed = writtenWorkbook({ sheets: { Main: {} } }),
      sheet = changed.sheets[0]
    if (sheet === undefined) throw new Error('One sheet')
    const formula = readFormula('=A5*SUM(A3:A5)', { book: changed, sheet })
    if (isRefusal(formula)) throw new Error(formula.message)
    const shown = (): string => writeFormula(formula, { book: changed, sheet })
    sheet.rows.insert(rowKey(2), [{ first: rowKey(2_000_000), count: rowKey(3) }])
    expect(shown()).toBe('A8*SUM(A6:A8)')
    sheet.rows.remove([{ first: rowKey(5), count: rowKey(1) }], [], false)
    expect(shown()).toBe('#REF!*SUM(A6:A7)')
    sheet.rows.remove([{ first: rowKey(3), count: rowKey(2) }], [], false)
    expect(shown()).toBe('#REF!*SUM(#REF!)')
  })
})
