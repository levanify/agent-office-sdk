import { expect, it } from 'vitest'
import { rankExamples } from './rank-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

const scores = { A1: 7, A2: 0, A3: 2, A4: 7, A5: -2, A6: 1, A7: 7, A8: 1 }

it('N05 compares PERCENTILE.EXC with independent ordered positions [cap:FN-PERCENTILE_EXC]', () => {
  for (const [formula, reference] of rankExamples['PERCENTILE.EXC']) expect(resultOfFormula(formula, scores), formula).toBe(reference)
})

it('N05 compares QUARTILE.EXC with independent ordered positions [cap:FN-QUARTILE_EXC]', () => {
  for (const [formula, reference] of rankExamples['QUARTILE.EXC']) expect(resultOfFormula(formula, scores), formula).toBe(reference)
})

it('N05 compares PERCENTRANK.INC with independent ordered positions [cap:FN-PERCENTRANK_INC]', () => {
  for (const [formula, reference] of rankExamples['PERCENTRANK.INC']) expect(resultOfFormula(formula, scores), formula).toBe(reference)
})

it('N05 compares PERCENTRANK.EXC with independent ordered positions [cap:FN-PERCENTRANK_EXC]', () => {
  for (const [formula, reference] of rankExamples['PERCENTRANK.EXC']) expect(resultOfFormula(formula, scores), formula).toBe(reference)
})

it('N05 compares RANK.AVG with independent ordered positions [cap:FN-RANK_AVG]', () => {
  for (const [formula, reference] of rankExamples['RANK.AVG']) expect(resultOfFormula(formula, scores), formula).toBe(reference)
})

it('N05 avoids overflow when PERCENTILE interpolates between opposite extremes [cap:FN-PERCENTILE]', () => {
  expect(resultOfFormula('PERCENTILE(A1:A2,0.5)', { A1: -1E308, A2: 1E308 }), 'PERCENTILE').toBe(0)
})

it('N05 avoids overflow when PERCENTILE.INC interpolates between opposite extremes [cap:FN-PERCENTILE_INC]', () => {
  expect(resultOfFormula('PERCENTILE.INC(A1:A2,0.5)', { A1: -1E308, A2: 1E308 }), 'PERCENTILE.INC').toBe(0)
})

it('N05 avoids overflow when QUARTILE interpolates between opposite extremes [cap:FN-QUARTILE]', () => {
  expect(resultOfFormula('QUARTILE(A1:A2,2)', { A1: -1E308, A2: 1E308 }), 'QUARTILE').toBe(0)
})

it('N05 avoids overflow when QUARTILE.INC interpolates between opposite extremes [cap:FN-QUARTILE_INC]', () => {
  expect(resultOfFormula('QUARTILE.INC(A1:A2,2)', { A1: -1E308, A2: 1E308 }), 'QUARTILE.INC').toBe(0)
})

it('N05 avoids overflow when PERCENTRANK interpolates between opposite extremes [cap:FN-PERCENTRANK]', () => {
  expect(resultOfFormula('PERCENTRANK(A1:A2,0)', { A1: -1E308, A2: 1E308 }), 'PERCENTRANK').toBe(0.5)
})

it('N05 uses finite median positions for all four aggregate selectors [cap:FN-AGGREGATE]', () => {
  for (const code of [18, 19, 16, 17]) {
    const part = code % 2 === 0 ? 0.5 : 2
    expect(resultOfFormula('AGGREGATE(' + code + ',6,A1:A3,' + part + ')', { A1: -1E308, A2: '=NA()', A3: 1E308 }), 'AGGREGATE').toBe(0)
  }
})

it('N05 checks percentile boundaries, rank precision and missing scores [cap:FN-PERCENTILE_EXC] [cap:FN-QUARTILE_EXC] [cap:FN-PERCENTRANK_INC] [cap:FN-PERCENTRANK_EXC] [cap:FN-RANK_AVG]', () => {
  for (const formula of ['PERCENTILE.EXC(A1:A8,0.1)', 'PERCENTILE.EXC(A1:A8,0.9)', 'PERCENTILE.EXC(A1:A8,0)', 'QUARTILE.EXC(A1:A8,4)', 'QUARTILE.EXC(A1:A2,1)', 'PERCENTRANK.INC(B1:B2,0)', 'PERCENTRANK.EXC(A1:A8,1,0)']) expect(resultOfFormula(formula, scores), formula).toBe('#NUM!')
  for (const formula of ['PERCENTRANK.INC(A1:A8,8)', 'PERCENTRANK.EXC(A1:A8,-3)', 'RANK.AVG(3,A1:A8)']) expect(resultOfFormula(formula, scores), formula).toBe('#N/A')
  for (const formula of ['QUARTILE.EXC(A1:A8)', 'PERCENTILE.EXC(A1:A8,"bad")', 'RANK.AVG(7)']) expect(resultOfFormula(formula, scores), formula).toBe('#VALUE!')
  expect(resultOfFormula('QUARTILE.EXC(A1:A8,2.9)', scores)).toBe(1.5)
  expect(resultOfFormula('PERCENTILE.EXC(A1:A8,"0.5")', scores)).toBe(1.5)
  expect(resultOfFormula('PERCENTRANK.INC(A1:A8,1,5)', scores)).toBe(0.28571)
  expect(resultOfFormula('PERCENTRANK.EXC(A1:A8,1,5)', scores)).toBe(0.33333)
  expect(resultOfFormula('PERCENTRANK.EXC({5},5)')).toBe(0.5)
  expect(resultOfFormula('PERCENTILE.EXC(A1:A2,0.5)', { A1: -1E308, A2: 1E308 })).toBe(0)
})

it('N05 updates ranks across tied values and nonnumeric cells [cap:FN-PERCENTILE_EXC] [cap:FN-QUARTILE_EXC] [cap:FN-PERCENTRANK_INC] [cap:FN-PERCENTRANK_EXC] [cap:FN-RANK_AVG]', () => {
  const book = worked({
    A1: 1, A2: 2, A3: 3, A4: 'ignored', A5: false,
    B1: '=PERCENTILE.EXC(A1:A6,0.75)', B2: '=QUARTILE.EXC(A1:A6,1)', B3: '=PERCENTRANK.INC(A1:A6,2)',
    B4: '=PERCENTRANK.EXC(A1:A6,2)', B5: '=RANK.AVG(2,A1:A6)',
  })
  const read = () => book.values('B1', 'B2', 'B3', 'B4', 'B5')
  expect(read()).toEqual([3, 1, 0.5, 0.5, 2])
  book.type({ A3: 2 })
  expect(read()).toEqual([2, 1, 0.5, 0.5, 1.5])
  book.type({ A6: '=1/0' })
  expect(read()).toEqual(Array(5).fill('#DIV/0!'))
})
