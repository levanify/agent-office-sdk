import { describe, expect, it } from 'vitest'
import { resultOfFormula as result, worked } from './worked-workbook.ts'

describe('nested formulas', () => {
  it('N04 finds the right one of 64 levels of IF', () => {
    let deep = '"none"'
    for (let i = 64; i >= 1; i--) deep = `IF(A1=${i},"level ${i}",${deep})`
    for (const i of [1, 2, 33, 63, 64]) expect(result(deep, { A1: i })).toBe(`level ${i}`)
    expect(result(deep, { A1: 99 })).toBe('none')
  })
  it('N04 takes one branch and leaves the others alone', () => {
    const banded = 'IF(ISERROR(A1/B1),"n/a",IF(A1/B1>0.5,"high",IF(A1/B1>0.2,"mid",IF(A1/B1>=0,"low","negative"))))'
    expect(
      [
        [1, 0],
        [3, 4],
        [1, 4],
        [1, 10],
        [-1, 4],
      ].map(([a = 0, b = 0]) => result(banded, { A1: a, B1: b })),
    ).toEqual(['n/a', 'high', 'mid', 'low', 'negative'])
  })
  it('N04 follows 20,000 cells that each need the one before', () => {
    const made = worked({
      A1: 1,
      ...Object.fromEntries(Array.from({ length: 19_999 }, (_, i) => [`A${i + 2}`, `=A${i + 1}+1`])),
    })
    expect(made.value('A20000')).toBe(20_000)
    expect(made.type({ A1: 2 })).toHaveLength(19_999)
    expect(made.value('A20000')).toBe(20_001)
  })
  it('N24 refuses ranges of different shapes and places outside the sheet', () => {
    const cells = { A1: 5, A2: 42, B1: 1, B2: 1 }
    expect(result('SUMIFS(A1:A1,B1:B2,1)', cells)).toBe('#VALUE!')
    expect(result('SUMIFS(A1:A2,B1:B2,1)', cells)).toBe(47)
    expect(result('OFFSET(A1048576,1,0)')).toBe('#REF!')
    expect(result('OFFSET(A1,0,0,0)')).toBe('#REF!')
    expect(result('INDEX({1,2;3,4},1,3)')).toBe('#REF!')
    expect(result('INDEX({1,2;3,4},-1,1)')).toBe('#VALUE!')
    expect(result('VLOOKUP(1,A1:B2,3,FALSE)', cells)).toBe('#N/A')
    expect(result('VLOOKUP(5,A1:B2,3,FALSE)', cells)).toBe('#REF!')
  })
  it('N11 reads zero in INDEX as the whole row or column', () => {
    expect(
      [
        'INDEX({1,2;3,4},2,2)',
        'SUM(INDEX({1,2;3,4},0,2))',
        'SUM(INDEX({1,2;3,4},2,0))',
        'SUM(INDEX({1,2;3,4},2))',
        'SUM(INDEX(A1:B3,0,1))',
        'SUM(A1:INDEX(A1:A3,2))',
      ].map((f) => result(f, { A1: 1, A2: 2, A3: 4, B1: 100 })),
    ).toEqual([4, 6, 7, 7, 7, 3])
  })
  it('N19 takes the size of a range from what is written, and not from how much is filled', () => {
    for (const far of [{}, { D3: 999 }, { D9: 1 }]) {
      expect(result('SUMPRODUCT(A1:A2,B1:B3)', { A1: 2, B1: 3, ...far }, 'C1')).toBe('#VALUE!')
      expect(result('SUMPRODUCT(A1:A4,B2:B5)', { A1: 2, B2: 3, ...far }, 'C1')).toBe(6)
      expect(result('SUMPRODUCT((A1:A4+1)*(B2:B5+1))', { A1: 2, B2: 3, ...far }, 'C4')).toBe(15)
    }
    expect(result('SUMPRODUCT((A:A>1)*(B:B))', { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 })).toBe(50)
    expect(result('SUM(A:A)', { A1: 1, A500000: 2 })).toBe(3)
  })
  it('N06 counts what is written in the formula otherwise than what is in a cell', () => {
    expect([
      result('COUNT(TRUE,"5")'),
      result('COUNT(TRUE,"five")'),
      result('COUNT(A1:A2)', { A1: true, A2: '5' }),
      result('COUNTA(A1:A3,"")', { A1: '', A2: 0 }),
    ]).toEqual([2, 1, 0, 3])
  })
  it('N06 treats blank, zero and empty text as Excel does', () => {
    const cells = { B1: '', C1: 0 }
    expect(
      [
        'A1',
        'A1=0',
        'A1=""',
        'B1=0',
        'B1=""',
        'A1&"x"',
        'AVERAGE(A1:C1)',
        'A1+1',
        'B1+1',
        'IF(A1,1,2)',
        'A1=FALSE',
        'A1<1',
        'SUMIFS(C1:C1,A1:A1,"")',
      ].map((f) => result(f, cells)),
    ).toEqual([0, true, true, false, true, 'x', 0, 1, '#VALUE!', 2, true, true, 0])
  })
  it('N08 drops the tiny rest only of the last + or -', () => {
    expect([
      result('1.1-1-0.1'),
      result('(1.1-1-0.1)'),
      result('(1.1-1-0.1)*1'),
      result('1.1-1-0.1=0'),
      result('1.1-1=0.1'),
    ]).toEqual([0, 1.1 - 1 - 0.1, 1.1 - 1 - 0.1, false, true])
    expect(result('(43.1-43.2)+1')).toBe(43.1 - 43.2 + 1)
  })
  it('N09 passes on the first error, and lets IFERROR replace it', () => {
    expect(
      [
        '1/0+NA()',
        'A1/0+A2',
        'SUM(A2:A3)',
        'IFERROR(SUM(A2:A3),-1)',
        'ISERROR("#N/A")',
        'ISERROR(#N/A)',
        'MAX(1,#NUM!)',
        'A2&"x"',
        'IF(#REF!,1,2)',
      ]
        .slice(1)
        .map((f) => result(f, { A1: 1, A2: { formula: '=#NULL!' }, A3: 3 })),
    ).toEqual(['#DIV/0!', '#NULL!', -1, false, true, '#NUM!', '#NULL!', '#REF!'])
  })
  it("N03 works out minus signs, powers, percentages and overlaps in Excel's order", () => {
    expect(
      [
        '-2^2',
        '2^3^2',
        '2^-1',
        '0^0',
        '0^-1',
        '(-8)^(1/3)',
        '10%^2',
        '-3%',
        'SUM(A1:B2 B1:C3)',
        '1=1=TRUE',
        '"a"<"B"',
        '1&2+3',
      ].map((f) => result(f, { A1: 1, B1: 10, B2: 20 })),
    ).toEqual([4, 64, 0.5, '#NUM!', '#DIV/0!', -2, 0.010000000000000002, -0.03, 30, true, true, '15'])
  })
  it('N17 finds the nearest value in sorted lists, and the first that is the same in any', () => {
    const cells = { A1: 10, A2: 20, A3: 30, B1: 'ten', B2: 'twenty', B3: 'thirty' }
    expect(
      [
        'MATCH(25,A1:A3)',
        'MATCH(5,A1:A3)',
        'MATCH(20,A1:A3,0)',
        'MATCH(25,{30,20,10},-1)',
        'MATCH("T*",B1:B3,0)',
        'VLOOKUP(29,A1:B3,2)',
        'VLOOKUP(29,A1:B3,2,FALSE)',
        'MATCH("20",A1:A3,0)',
      ].map((f) => result(f, cells)),
    ).toEqual([2, '#N/A', 2, 1, 1, 'twenty', '#N/A', '#N/A'])
  })
  it('N07 matches text and numbers in conditions as Excel does', () => {
    const cells = { A1: 5, A2: '5', A3: 'five', A5: '', A6: 'Fiver', B1: 1, B2: 2, B3: 4, B4: 8, B5: 16, B6: 32 }
    expect(
      ['5', '"5"', '">4"', '"<>"', '""', '"f*"', '"five"', '"<>5"', '"="'].map((c) =>
        result(`SUMIF(A1:A6,${c},B1:B6)`, cells),
      ),
    ).toEqual([3, 3, 1, 55, 24, 36, 4, 62, 8])
  })
  it('N22 lets INDEX work out its first input for every cell, also in an ordinary formula of an older file', () => {
    const plain = (formula: string): { readonly formula: string; readonly kind: 'plain' } => ({
      formula,
      kind: 'plain',
    })
    const made = worked({
      A1: 1,
      A2: 2,
      A3: 3,
      B1: 5,
      B2: 6,
      B3: 5,
      C1: plain('MAX(INDEX((B1:B3=5)*A1:A3,0))'),
      C2: plain('MATCH(1,INDEX((A1:A3=3)*(B1:B3=5),0),0)'),
      C3: plain('INDEX(A1:A3,2)'),
      C4: plain('SUM(INDEX(A1:B3,0,2))'),
    })
    expect(made.values('C1', 'C2', 'C3', 'C4')).toEqual([3, 3, 2, 16])
  })
})
