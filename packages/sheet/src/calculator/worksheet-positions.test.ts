import { expect, it } from 'vitest'
import { tabsExamples } from './tabs-examples.data.ts'
import { resultOfFormula, WorkedWorkbook } from './worked-workbook.ts'

function position(formula: string) {
  const book = new WorkedWorkbook({ sheets: { Alpha: { Z1: '=' + formula }, Beta: { A1: '=NA()' }, Gamma: {}, 'Final Plan': {}, Omega: {} } })
  book.settle()
  return book.value('Z1')
}

it('N05 finds SHEET positions from names and references including error cells [cap:FN-SHEET]', () => {
  for (const [formula, reference] of tabsExamples.SHEET) expect(position(formula), formula).toBe(reference)
})

it('N05 counts SHEETS in every inclusive span across five tabs [cap:FN-SHEETS]', () => {
  for (const [formula, reference] of tabsExamples.SHEETS) expect(position(formula), formula).toBe(reference)
})

it('N05 checks tab reference boundaries for bad names, nonreferences and arity [cap:FN-SHEET] [cap:FN-SHEETS]', () => {
  expect(resultOfFormula('SHEET("missing")')).toBe('#N/A')
  expect(resultOfFormula('SHEET(1)')).toBe('#VALUE!')
  expect(resultOfFormula('SHEETS("S")')).toBe('#REF!')
  expect(resultOfFormula('SHEET(NA())')).toBe('#N/A')
  expect(resultOfFormula('SHEETS(1/0)')).toBe('#DIV/0!')
  expect(resultOfFormula('SHEETS(1,2)')).toBe('#VALUE!')
  expect(resultOfFormula('SHEET(1,2)')).toBe('#VALUE!')
})

it('N02 keeps the caller, a defined reference and the whole book distinct [cap:FN-SHEET] [cap:FN-SHEETS]', () => {
  const book = new WorkedWorkbook({
    sheets: { Jan: {}, Feb: {}, Mar: { A1: '=SHEET()', B1: '=SHEET(Price)', C1: '=SHEETS(Price)', D1: '=SHEETS()', E1: '=SHEETS((Jan!B1,Jan!D1))' } },
    names: { Price: 'Feb!$A$1' },
  })
  book.settle()
  expect(book.values('Mar!A1', 'Mar!B1', 'Mar!C1', 'Mar!D1', 'Mar!E1')).toEqual([3, 2, 1, 3, 1])
})
