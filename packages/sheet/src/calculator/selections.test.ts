import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 handles selection boundaries and propagates errors [cap:FN-COMBIN] [cap:FN-COMBINA]', () => {
  for (const name of ['COMBIN', 'COMBINA']) {
    const result = (argumentsText: string) => resultOfFormula(name + '(' + argumentsText + ')')
    expect(result('5.9,2.8')).toBe(name === 'COMBIN' ? 10 : 15)
    expect(result('"4",TRUE')).toBe(4)
    expect(result('4,FALSE')).toBe(1)
    expect(result('4,A1')).toBe(1)
    expect(result('4,1/0')).toBe('#DIV/0!')
    expect(result('NA(),2')).toBe('#N/A')
    for (const args of ['4', '4,2,1', '"x",2', '2,"z"']) expect(result(args)).toBe('#VALUE!')
    for (const args of ['-2,0', '4,-1', '1E100,1E99', '1030,515']) expect(result(args)).toBe('#NUM!')
    expect(result('2,3')).toBe(name === 'COMBIN' ? '#NUM!' : 4)
    expect(result('1E100,1')).toBe(1e100)
  }
})

it('N05 broadcasts selection counts and updates dependent totals [cap:FN-COMBIN] [cap:FN-COMBINA]', () => {
  const book = worked({ A1: 4, A2: 5, B1: '=COMBIN(A1:A2,{2,3})', D1: '=COMBINA(A1:A2,{2,3})', F1: '=SUM(B1:E2)' })
  expect(book.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual([6, 4, 10, 20, 110])
  book.type({ A2: 4 })
  expect(book.value('F1')).toBe(80)
  expect(resultOfFormula('7384942649010080-7384942649010079')).toBe(0)
  expect(resultOfFormula('COMBIN(56,27)-7384942649010079')).toBe(0)
  expect(resultOfFormula('(COMBIN(56,27)-7384942649010079)*2')).toBe(8)
})
