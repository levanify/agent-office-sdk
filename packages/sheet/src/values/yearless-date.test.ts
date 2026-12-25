import { describe, expect, it } from 'vitest'
import { resultOfFormula } from '../calculator/worked-workbook.ts'

describe('dates written as text', () => {
  it.each([
    ['DATEVALUE("1Jan2024")', 45292],
    ['DATEVALUE("Jan1, 2024")', 45292],
    ['MONTH("January"&1)', 1],
    ['MONTH(1&"Feb")', 2],
    ['DAY("29 Feb")', 29],
    ['TEXTJOIN(",",,{"a","","b"})', 'a,b'],
  ])('F05 works out %s', (formula, result) => {
    expect(resultOfFormula(formula)).toEqual(result)
  })
})
