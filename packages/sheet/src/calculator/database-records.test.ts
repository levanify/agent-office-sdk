import { expect, it } from 'vitest'
import { recordsExamples } from './records-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares DSUM with independently selected records [cap:FN-DSUM]', () => {
  for (const [formula, reference] of recordsExamples.DSUM) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DCOUNT with independently selected records [cap:FN-DCOUNT]', () => {
  for (const [formula, reference] of recordsExamples.DCOUNT) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DCOUNTA with independently selected records [cap:FN-DCOUNTA]', () => {
  for (const [formula, reference] of recordsExamples.DCOUNTA) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares DGET with independently selected records [cap:FN-DGET]', () => {
  for (const [formula, reference] of recordsExamples.DGET) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks database records boundaries for invalid fields, incomplete criteria and arity [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', () => {
  for (const name of ['DSUM', 'DCOUNT', 'DCOUNTA', 'DGET']) {
    for (const args of ['(1,2)', '(1,2,3,4)', '({"N";1},0,{"N";1})', '({"N";1},2,{"N";1})', '({"N";1},"x",{"N";1})', '({"N";1},1,{"x";1})', '({"N";1},1,"N")']) {
      expect(resultOfFormula(name + args), name + args).toBe('#VALUE!')
    }
    expect(resultOfFormula(name + '({"N";1},NA(),{"N";1})')).toBe('#N/A')
  }
})

it('N02 updates counts, totals and unique records after changing database and criteria cells [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'City', B1: 'Value', A2: 'Oak', B2: 2, A3: 'Oaks', B3: 'text', A4: 'Bay', B4: '=NA()', A5: 'Oak',
    C1: 'City', C2: 'Oa', D1: '=DSUM(A1:B5,2,C1:C2)', D2: '=DCOUNT(A1:B5,"Value",C1:C2)', D3: '=DCOUNTA(A1:B5,2,C1:C2)',
    D4: '=DGET(A1:B5,2,C1:C2)', D5: '=DCOUNT(A1:B5,,C1:C2)', D6: '=DCOUNTA(A1:B5,,C1:C2)', D7: '=D1+D2',
  })
  const read = () => book.values('D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'D7')
  expect(read()).toEqual([2, 1, 2, '#NUM!', 3, 3, 3])
  book.type({ C2: 'Oaks' })
  expect(read()).toEqual([0, 0, 1, 'text', 1, 1, 0])
  book.type({ C2: 'Bay' })
  expect(read()).toEqual(['#N/A', 0, 1, '#N/A', 1, 1, '#N/A'])
  book.type({ C2: 'Other' })
  expect(read()).toEqual([0, 0, 0, '#VALUE!', 0, 0, 0])
  book.type({ C2: undefined, B4: 9 })
  expect(read()).toEqual([11, 2, 3, '#NUM!', 4, 4, 13])
})

it('N05 distinguishes escaped wildcards, exact equality and empty database fields [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', () => {
  expect(resultOfFormula('DGET({"Key","V";"*",4;"oak",3},2,{"Key";"~*"})')).toBe(4)
  expect(resultOfFormula('DSUM({"Key","V";"oak",1;"oaks",2},2,{"Key";"=oak"})')).toBe(1)
  expect(resultOfFormula('DCOUNT({"Key","V";1,TRUE;2,""},2,{"Key";">0"})')).toBe(0)
  expect(resultOfFormula('DCOUNTA({"Key","V";1,TRUE;2,""},2,{"Key";">0"})')).toBe(2)
  expect(resultOfFormula('DSUM({"V";1E30;1;-1E30},1,{"V";"<>0"})')).toBe(1)
})
