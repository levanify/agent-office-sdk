import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

it('N05 keeps the hypothesis when a pair of opposite observations cancels [cap:FN-Z_TEST]', () => {
  expect(resultOfFormula('Z.TEST({1E308,-1E308},1,1)')).toBeCloseTo(0.9213503964748574, 13)
  expect(resultOfFormula('Z.TEST({-1E308,1E308},1,1)')).toBeCloseTo(0.9213503964748574, 13)
  expect(resultOfFormula('Z.TEST({-1E250,1E250},1E-250,1E-250)')).toBeCloseTo(0.9213503964748574, 13)
})

it('N05 retains the nonzero tested mean and a small observation in either order [cap:FN-ZTEST]', () => {
  expect(resultOfFormula('ZTEST({1E308,1,-1E308},1,1)')).toBeCloseTo(0.8758934605050381, 13)
  expect(resultOfFormula('ZTEST({1,-1E308,1E308},1,1)')).toBeCloseTo(0.8758934605050381, 13)
  expect(resultOfFormula('ZTEST({-1E308,1E308},-1,1)')).toBeCloseTo(0.07864960352514258, 13)
})
