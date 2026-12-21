import { expect, it } from 'vitest'
import { renderExamples } from './render-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 renders VALUETOTEXT with general numbers and quoted string literals [cap:FN-VALUETOTEXT]', () => {
  for (const [formula, reference] of renderExamples.VALUETOTEXT) expect(resultOfFormula(formula), formula).toBe(reference)
  expect(resultOfFormula('ISTEXT(VALUETOTEXT(NA()))')).toBe(true)
  expect(resultOfFormula('VALUETOTEXT(1/0,1)')).toBe('#DIV/0!')
  expect(resultOfFormula('VALUETOTEXT(1/3)')).toBe('0.333333333333333')
})

it('N05 renders ARRAYTOTEXT preserving shape and strict formula syntax [cap:FN-ARRAYTOTEXT]', () => {
  for (const [formula, reference] of renderExamples.ARRAYTOTEXT) {
    expect(resultOfFormula(formula), formula).toBe(reference)
    if (reference.startsWith('{')) expect(resultOfFormula('ARRAYTOTEXT(' + reference + ',1)')).toBe(reference)
  }
  expect(resultOfFormula('ARRAYTOTEXT(A1:B2,1)', { A1: '=NA()', B1: 'TRUE', B2: true })).toBe('{#N/A,"TRUE";,TRUE}')
})

it('N05 rejects invalid text conversion boundaries and oversized escaped strings [cap:FN-ARRAYTOTEXT] [cap:FN-VALUETOTEXT]', () => {
  for (const name of ['ARRAYTOTEXT', 'VALUETOTEXT']) {
    for (const args of ['()', '(1,2,3)', '(1,0.5)', '(1,2)', '(1,-1)', '(1,"bad")']) expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    expect(resultOfFormula(name + '(1,NA())')).toBe('#N/A')
    expect(resultOfFormula(name + '(REPT("""",16384),1)')).toBe('#VALUE!')
  }
  expect(resultOfFormula('LEN(ARRAYTOTEXT(REPT("a",32763),1))')).toBe(32767)
  expect(resultOfFormula('LEN(VALUETOTEXT(REPT("a",32765),1))')).toBe(32767)
  expect(resultOfFormula('ARRAYTOTEXT(A1:A20000)')).toBe('#VALUE!')
})

it('N12 recalculates row delimiters and spilled typed values after edits [cap:FN-ARRAYTOTEXT] [cap:FN-VALUETOTEXT]', () => {
  const book = worked({ A1: 'test', A2: false, B1: 0, B2: 1, C1: '=ARRAYTOTEXT(A1:A2,B1:B2)', D1: '=VALUETOTEXT(A1:A2,1)' })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual(['test, FALSE', '{"test";FALSE}', '"test"', 'FALSE'])
  book.type({ A1: '=1/0', A2: '12' })
  expect(book.values('C1', 'C2', 'D1', 'D2')).toEqual(['#DIV/0!, 12', '{#DIV/0!;"12"}', '#DIV/0!', '"12"'])
})
