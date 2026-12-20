import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 tests parity, truncation and factorial boundaries [cap:FN-FACT] [cap:FN-FACTDOUBLE]', () => {
  for (const name of ['FACT', 'FACTDOUBLE']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    expect(result('5.9')).toBe(name === 'FACT' ? 120 : 15)
    expect(result('"4"')).toBe(name === 'FACT' ? 24 : 8)
    for (const args of ['TRUE', 'FALSE', 'A1']) expect(result(args)).toBe(1)
    for (const args of ['', '1,2', '"x"']) expect(result(args)).toBe('#VALUE!')
    for (const args of ['-2', '1E100', name === 'FACT' ? '171' : '301']) expect(result(args)).toBe('#NUM!')
    expect(result('NA()')).toBe('#N/A')
  }
})

it('N05 tests order, replacement and permutation boundaries [cap:FN-PERMUT] [cap:FN-PERMUTATIONA]', () => {
  for (const name of ['PERMUT', 'PERMUTATIONA']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    expect(result('4.9,2.8')).toBe(name === 'PERMUT' ? 12 : 16)
    expect(result('"4",TRUE')).toBe(4)
    for (const args of ['4,FALSE', '4,A1']) expect(result(args)).toBe(1)
    for (const args of ['4', '4,2,1', '"x",2', '2,"z"']) expect(result(args)).toBe('#VALUE!')
    for (const args of ['-2,0', '4,-1', '1E100,1E99', '171,171']) expect(result(args)).toBe('#NUM!')
    expect(result('0,1')).toBe(name === 'PERMUT' ? '#NUM!' : 0)
    expect(result('4,1/0')).toBe('#DIV/0!')
    expect(result('1E100,1')).toBe(1e100)
  }
  expect(resultOfFormula('PERMUT(2,3)')).toBe('#NUM!')
  expect(resultOfFormula('PERMUTATIONA(2,3)')).toBe(8)
  expect(resultOfFormula('PERMUTATIONA(1,1E100)')).toBe(1)
  expect(resultOfFormula('PERMUTATIONA(2,1024)')).toBe('#NUM!')
})

it('N05 spills and recalculates ordered products [cap:FN-FACT] [cap:FN-FACTDOUBLE] [cap:FN-PERMUT] [cap:FN-PERMUTATIONA]', () => {
  const book = worked({ A1: 4, A2: 5, B1: '=FACT(A1:A2)', C1: '=FACTDOUBLE(A1:A2)', D1: '=PERMUT(A1:A2,2)', E1: '=PERMUTATIONA(A1:A2,2)', F1: '=SUM(B1:E2)' })
  expect(book.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual([24, 8, 12, 16, 240])
  book.type({ A2: 4 })
  expect(book.value('F1')).toBe(120)
})
