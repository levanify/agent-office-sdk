import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

it('N05 keeps the first tied mode and the full set of modes consistent [cap:FN-MODE] [cap:FN-MODE_SNGL] [cap:FN-MODE_MULT]', () => {
  const sample = '({7,3,3,7,1})'
  expect([resultOfFormula('MODE' + sample), resultOfFormula('MODE.SNGL' + sample), resultOfFormula('SUM(MODE.MULT' + sample + ')')]).toEqual([7, 7, 10])
})

it('N05 gives exact agreement probability one for identical observed and expected counts [cap:FN-CHISQ_TEST] [cap:FN-CHITEST]', () => {
  const samples = '({3,6,9},{3,6,9})'
  expect([resultOfFormula('CHISQ.TEST' + samples), resultOfFormula('CHITEST' + samples)]).toEqual([1, 1])
})

it('N05 matches one degree Student quartiles to the Cauchy distribution [cap:FN-CONFIDENCE_T] [cap:FN-TINV] [cap:FN-T_INV] [cap:FN-T_INV_2T]', () => {
  const values = ['CONFIDENCE.T(0.5,2,2)', 'TINV(0.5,1)', 'T.INV(0.75,1)', 'T.INV.2T(0.5,1)'].map(formula => resultOfFormula(formula))
  expect(values).toEqual([expect.closeTo(Math.SQRT2, 13), expect.closeTo(1, 13), expect.closeTo(1, 13), expect.closeTo(1, 13)])
})

it('N05 checks both endpoints of an interval bounded by its sample margin [cap:FN-ISBETWEEN] [cap:FN-MARGINOFERROR]', () => {
  const margin = 'MARGINOFERROR({0,2},0.5)'
  expect(resultOfFormula(margin)).toBeCloseTo(1, 13)
  expect([resultOfFormula('ISBETWEEN(0,0,2,FALSE,TRUE)'), resultOfFormula('ISBETWEEN(2,0,2,FALSE,TRUE)')]).toEqual([false, true])
})
