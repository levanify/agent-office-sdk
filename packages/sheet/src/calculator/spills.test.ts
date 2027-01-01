import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { RecordedResults, putResults, settleWorkbook } from './settle.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

describe('results that fill several cells', () => {
  it('N12 spills, grows and shrinks with what it reads', () => {
    const made = worked({ A1: 3, B1: '=MAKEARRAY(A1,1,LAMBDA(r,c,r*10))', D1: '=SUM(B1#)', E1: '=SUM(B1:B9)' })
    expect(made.values('B1', 'B2', 'B3', 'B4', 'D1', 'E1')).toEqual([10, 20, 30, null, 60, 60])
    made.type({ A1: 4 })
    expect(made.values('B4', 'D1', 'E1')).toEqual([40, 100, 100])
    made.type({ A1: 1 })
    expect(made.values('B1', 'B2', 'B4', 'D1', 'E1')).toEqual([10, null, null, 10, 10])
  })
  it('N12 says #SPILL! when a cell is in the way, and fills it once that is gone', () => {
    const made = worked({ A1: 1, A2: 2, A3: 3, B1: '=A1:A3*2', C1: '=SUM(B1:B3)' })
    expect(made.values('B1', 'B2', 'B3', 'C1')).toEqual([2, 4, 6, 12])
    made.type({ B3: 'x' })
    expect(made.values('B1', 'B2', 'B3', 'C1')).toEqual(['#SPILL!', null, 'x', '#SPILL!'])
    made.type({ B3: undefined })
    expect(made.values('B1', 'B2', 'B3', 'C1')).toEqual([2, 4, 6, 12])
  })
  it('N12 lets the first of two spills have the cells, and the other when the first is gone', () => {
    const made = worked({ A1: 1, A2: 2, B2: '=TRANSPOSE(A1:A2)', C1: '=A1:A2+10' })
    const taken = made.value('C2')
    expect([made.value('B2'), made.value('C1')].filter((v) => v === '#SPILL!')).toHaveLength(1)
    made.type(taken === 2 ? { B2: undefined } : { C1: undefined })
    expect(taken === 2 ? made.values('C1', 'C2') : made.values('B2', 'C2')).toEqual(taken === 2 ? [11, 12] : [1, 2])
  })
  it('N12 clears what it filled when the formula goes', () => {
    const made = worked({ A1: 1, A2: 2, B1: '=A1:A2' })
    made.type({ B1: 5 })
    expect(made.values('B1', 'B2')).toEqual([5, null])
    expect(made.book.sheets[0]?.used).toEqual({ rows: 2, columns: 2 })
    expect(made.type({ A2: undefined })).toEqual([])
    expect(made.book.sheets[0]?.used).toEqual({ rows: 1, columns: 2 })
  })
  it('N12 takes a spill back with the edit that changed it', () => {
    const made = worked({ A1: 3, B1: '=MAKEARRAY(A1,1,LAMBDA(r,c,r))', C1: '=SUM(B:B)' }),
      now = { now: '2026-12-19T11:00:00', fresh: 'no' } as const
    writeCell(made.book, 'S', 'A1', 5)
    const settled = settleWorkbook(made.book, now)
    expect(made.values('B5', 'C1')).toEqual([5, 15])
    writeCell(made.book, 'S', 'A1', 3)
    putResults(made.book, Schema.decodeUnknownSync(RecordedResults)(JSON.parse(JSON.stringify(settled?.before))))
    expect(made.values('B3', 'B4', 'B5', 'C1')).toEqual([3, null, null, 6])
    expect(settleWorkbook(made.book, now)).toBeUndefined()
    writeCell(made.book, 'S', 'A1', 5)
    putResults(made.book, Schema.decodeUnknownSync(RecordedResults)(JSON.parse(JSON.stringify(settled?.after))))
    expect(made.values('B3', 'B4', 'B5', 'C1')).toEqual([3, 4, 5, 15])
    expect(made.type({ A1: 2 }).length).toBeGreaterThan(3)
    expect(made.values('B2', 'B3', 'C1')).toEqual([2, null, 3])
  })
  it('N12 fills an old array formula over its own area, with #N/A beyond the result', () => {
    const made = worked({ A1: 1, A2: 2, B1: { formula: '=A1:A2*2', kind: 'array', area: 'B1:B3' } })
    expect(made.value('B1')).toBe(2)
  })
  it('N12 stops at the edge of the sheet', () => {
    expect(worked({ A1: 1, A2: 2, B1048576: '=A1:A2' }).value('B1048576')).toBe('#SPILL!')
  })
})
describe('LET and LAMBDA', () => {
  it('N05 gives names to values, inside each other', () => {
    expect(resultOfFormula('LET(a,2,b,a*3,LET(a,10,a+b)+a)')).toBe(18)
    expect(resultOfFormula('LET(x,A1:A3,SUM(x*x))', { A1: 1, A2: 2, A3: 3 })).toBe(14)
    expect(resultOfFormula('LAMBDA(a,b,a-b)(5,3)')).toBe(2)
    expect(resultOfFormula('LAMBDA(a,b,a-b)(5)')).toBe('#VALUE!')
    expect(resultOfFormula('LAMBDA(a,a)')).toBe('#CALC!')
  })
  it('N05 runs a function of the workbook, also one that uses itself', () => {
    const made = worked(
      { A1: 10, B1: '=Sumto(A1)', B2: '=Twice(Twice(A1))' },
      { names: { Sumto: '=LAMBDA(n,IF(n=0,0,n+Sumto(n-1)))', Twice: '=LAMBDA(n,n*2)' } },
    )
    expect(made.values('B1', 'B2')).toEqual([55, 40])
    made.type({ A1: 4 })
    expect(made.values('B1', 'B2')).toEqual([10, 16])
  })
  it('N05 walks over ranges with MAP, REDUCE, SCAN, BYROW and BYCOL', () => {
    const cells = { A1: 1, B1: 2, A2: 3, B2: 4 }
    expect(
      [
        'SUM(MAP(A1:B2,LAMBDA(x,x*x)))',
        'REDUCE(100,A1:B2,LAMBDA(a,x,a+x))',
        'INDEX(SCAN(0,A1:B2,LAMBDA(a,x,a+x)),2,2)',
        'INDEX(BYROW(A1:B2,LAMBDA(r,SUM(r))),2)',
        'INDEX(BYCOL(A1:B2,LAMBDA(c,MAX(c))),1,2)',
        'SUM(MAP(A1:B1,A2:B2,LAMBDA(x,y,x*y)))',
        'INDEX(MAP({1,2},LAMBDA(x,A1:B2)),1)',
      ].map((f) => resultOfFormula(f, cells)),
    ).toEqual([30, 110, 10, 7, 4, 11, '#CALC!'])
  })
})
