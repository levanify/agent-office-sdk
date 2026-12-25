import { isRefusal } from '@office/core'
import { describe, expect, it } from 'vitest'
import { fileFormula, readFormula, writeFormula } from './formula-text.ts'
import { recentExamples } from './recent-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'
import { writtenWorkbook } from './written-workbook.ts'

const cells = { A1: 10, A2: 20, A3: 30, B1: 1, B2: 2, B3: 3, C1: 'a', C2: 'b', C3: 'bb' }
const book = writtenWorkbook({ sheets: { Plan: { A1: 1 } } }),
  [sheet] = book.sheets
function read(text: string) {
  if (sheet === undefined) throw new Error('There is no sheet')
  const where = { book, sheet },
    formula = readFormula(text, where)
  if (isRefusal(formula)) throw new Error(formula.message)
  return { formula, where }
}
const shown = (text: string): string => {
  const { formula, where } = read(text)
  return writeFormula(formula, where)
}
const inFile = (text: string): string => {
  const { formula, where } = read(text)
  return fileFormula(formula, where)
}

describe('functions that Excel added lately', () => {
  for (const [name, list] of Object.entries(recentExamples))
    it(`N05 works out ${name}`, () => {
      expect(
        list.map(([formula]) => {
          const value = resultOfFormula(formula, cells)
          return [formula, typeof value === 'string' && value.startsWith('#') ? { error: value } : value]
        }),
      ).toEqual(list)
    })
  it('N05 stops a pattern that would take for ever', () => {
    expect(resultOfFormula(`REGEXTEST("${'a'.repeat(60)}!","^(a+)+$")`, cells)).not.toBe(true)
  })
})

describe('the name of a function as an input', () => {
  it('N05 gives a function by its name to the functions that take a LAMBDA', () => {
    expect(
      ['SUM(BYROW(A1:B3,SUM))', 'REDUCE(0,A1:A3,SUM)', 'MAX(SCAN(0,A1:A3,SUM))', 'SUM(BYCOL(A1:B3,MAX))'].map((f) =>
        resultOfFormula(f, cells),
      ),
    ).toEqual([66, 60, 60, 33])
  })
  it('S04 writes it as Excel does, and reads it back', () => {
    expect(inFile('=BYROW(A1:B3,SUM)')).toBe('_xlfn.BYROW(A1:B3,_xleta.SUM)')
    expect(shown('=_xlfn.BYROW(A1:B3,_xleta.SUM)')).toBe('BYROW(A1:B3,SUM)')
    expect(inFile('=GROUPBY(A1:A3,B1:B3,HSTACK(SUM,PERCENTOF))')).toBe(
      '_xlfn.GROUPBY(A1:A3,B1:B3,_xlfn.HSTACK(_xleta.SUM,_xleta.PERCENTOF))',
    )
  })
})

describe('inputs that can be left out', () => {
  it('S04 writes an optional input of a LAMBDA as Excel does, and reads it back', () => {
    const file = '_xlfn.LAMBDA(_xlpm.a,_xlop.b,IF(_xlfn.ISOMITTED(_xlpm.b),_xlpm.a,_xlpm.b))(1)'
    expect(inFile('=LAMBDA(a,[b],IF(ISOMITTED(b),a,b))(1)')).toBe(file)
    expect(shown(`=${file}`)).toBe('LAMBDA(a,[b],IF(ISOMITTED(b),a,b))(1)')
  })
  it('N05 starts SCAN and REDUCE with the first value when there is no start', () => {
    expect(
      [
        'ARRAYTOTEXT(SCAN(,{2,3,4},LAMBDA(a,b,a*b)))',
        'REDUCE(,{2,3,4},LAMBDA(a,b,a*b))',
        'ARRAYTOTEXT(SCAN(1,{2,3,4},LAMBDA(a,b,a*b)))',
      ].map((f) => resultOfFormula(f, cells)),
    ).toEqual(['2, 6, 24', 24, '2, 6, 24'])
  })
})

describe('ranges without their empty ends', () => {
  it('S04 reads the form that Excel keeps in a file', () => {
    expect(shown('=SUM(_xlfn._TRO_TRAILING(A1:B9))')).toBe('SUM(TRIMRANGE(A1:B9,2,2))')
    expect(shown('=SUM(_xlfn._TRO_ALL(A:A))')).toBe('SUM(TRIMRANGE(A:A,3,3))')
    expect(shown('="a.:b"&A1')).toBe('"a.:b"&A1')
  })
  it('N12 grows with what is typed below it', () => {
    const made = worked({ A1: 1, A2: 2, B1: '=A1:.A9*10', C1: '=ROWS(B1#)' })
    expect(made.values('B1', 'B2', 'B3', 'C1')).toEqual([10, 20, null, 2])
    made.type({ A3: 3 })
    expect(made.values('B3', 'C1')).toEqual([30, 3])
  })
})

describe('arrays with one value', () => {
  it('N19 spills a function that is given an array with one value', () => {
    expect(resultOfFormula('SUM(SEQUENCE(XLOOKUP("b",C1:C3,B1:B3)))', cells)).toBe(3)
  })
  it('N12 reads one cell for the spill of a formula with one answer', () => {
    expect(worked({ A1: 2, B1: '=IF(A1>1,5,A1:A3)', C1: '=SUM(B1#)' }).value('C1')).toBe(5)
  })
  it('N11 totals each range that OFFSET gives for a list of places', () => {
    expect(
      ['SUM(SUBTOTAL(9,OFFSET(A1,{0;1;2},0)))', 'SUM(SUMIF(OFFSET(A1,{0;1},0,2),">10"))'].map((f) =>
        resultOfFormula(f, cells),
      ),
    ).toEqual([60, 70])
  })
})
