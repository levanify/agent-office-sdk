import { expect, it } from 'vitest'
import { readFormula } from './formula-text.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks integer aggregate boundaries [cap:FN-GCD] [cap:FN-LCM] [cap:FN-MULTINOMIAL]', () => {
  const { book } = worked({}), [sheet] = book.sheets
  if (sheet === undefined) throw new Error('Missing worksheet')
  for (const name of ['GCD', 'LCM', 'MULTINOMIAL']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    expect(result('')).toBe('#VALUE!')
    expect(result(Array(255).fill(0).join(','))).toBe(result('0'))
    expect(readFormula('=' + name + '(' + Array(256).fill(0).join(',') + ')', { book, sheet })).toMatchObject({ refused: 'invalid' })
    expect(result('"4",TRUE')).toBe(result('4,1'))
    expect(result('2,FALSE')).toBe(result('2,0'))
    expect(result('0,1/0')).toBe('#DIV/0!')
    expect(result('{2,4;6,-1}')).toBe('#NUM!')
    expect(result('{2,4;6,0}')).toBe(result('2,4,6,0'))
  }
  expect(resultOfFormula('GCD(2^53,1)')).toBe('#NUM!')
  expect(resultOfFormula('LCM(2^51,5,0)')).toBe(0)
  expect(resultOfFormula('LCM(2^51,5)')).toBe('#NUM!')
  expect(resultOfFormula('MULTINOMIAL(1,1E200)')).toBe(1E200)
  expect(resultOfFormula('MULTINOMIAL(1E200,1E200)')).toBe('#NUM!')
})

it('N05 updates an integer aggregate when a range changes type [cap:FN-GCD] [cap:FN-LCM] [cap:FN-MULTINOMIAL]', () => {
  const cells = worked({ A1: 2, A2: 4, A3: true, A4: 'words', B1: '=GCD(A1:A5)', B2: '=LCM(A1:A5)', B3: '=MULTINOMIAL(A1:A5)', B4: '=SUM(B1:B3)' })
  const values = () => cells.values('B1', 'B2', 'B3', 'B4')
  expect(values()).toEqual([2, 4, 15, 21])
  cells.type({ A4: 1 })
  expect(values()).toEqual([1, 4, 105, 110])
  cells.type({ A5: '=NA()' })
  expect(values()).toEqual(['#N/A', '#N/A', '#N/A', '#N/A'])
  cells.type({ A5: undefined })
  expect(values()).toEqual([1, 4, 105, 110])
})
