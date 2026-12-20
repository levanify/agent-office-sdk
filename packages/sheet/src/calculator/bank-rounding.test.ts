import { expect, it } from 'vitest'
import { bankExamples } from './bank-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 rounds exact decimal ties to an even result [cap:FN-ROUNDBANK]', () => {
  for (const [formula, answer] of bankExamples.ROUNDBANK) expect(resultOfFormula(formula), formula).toBe(answer)
  expect(resultOfFormula('ROUND(2.5,0)')).toBe(3)
  expect(resultOfFormula('ROUND(-2.5,0)')).toBe(-3)
})

it('N05 checks half-even boundaries [cap:FN-ROUNDBANK]', () => {
  const result = (args: string) => resultOfFormula('ROUNDBANK(' + args + ')')
  for (const args of ['', '1', '1,2,3', '"bad",2', '1,"bad"']) expect(result(args)).toBe('#VALUE!')
  expect(result('NA(),0')).toBe('#N/A')
  expect(result('"2.5",FALSE')).toBe(2)
  expect(result('TRUE,A1')).toBe(1)
  expect(result('1E308,-309')).toBe(0)
  expect(result('1.7E308,-308')).toBe('#NUM!')
  expect(result('1E308,310')).toBe(1E308)
})

it('N12 rerounds spilled values when the selected digit changes [cap:FN-ROUNDBANK]', () => {
  const cells = worked({ A1: 0, B1: '=ROUNDBANK({2.5,3.5,-4.5,5.5},A1)', B2: '=SUM(B1#)' })
  const read = () => cells.values('B1', 'C1', 'D1', 'E1', 'B2')
  expect(read()).toEqual([2, 4, -4, 6, 8])
  cells.type({ A1: 1 })
  expect(read()).toEqual([2.5, 3.5, -4.5, 5.5, 7])
})
