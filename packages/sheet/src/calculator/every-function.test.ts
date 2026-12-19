import { describe, expect, it } from 'vitest'
import { datesCases } from './dates-cases.data.ts'
import { datesPublishedCases } from './dates-published-cases.data.ts'
import { everydayCases } from './everyday-cases.data.ts'
import { excelCases } from './excel-cases.data.ts'
import { financeCases } from './finance-cases.data.ts'
import { financeDocumentedCases } from './finance-documented-cases.data.ts'
import { financePublishedCases } from './finance-published-cases.data.ts'
import { informationCases } from './information-cases.data.ts'
import { logicCases } from './logic-cases.data.ts'
import { lookupCases } from './lookup-cases.data.ts'
import { mathsCases } from './maths-cases.data.ts'
import { statisticsCases } from './statistics-cases.data.ts'
import { statisticsPublishedCases } from './statistics-published-cases.data.ts'
import { textCases } from './text-cases.data.ts'
import { functionCells } from './function-cells.data.ts'
import { publishedCases } from './published-cases.data.ts'
import { worked } from './worked-workbook.ts'

const rounded = (value: string | number | boolean | null) => typeof value === 'number' ? Number(value.toPrecision(12)) : value
const result = (formula: string, kind: 'plain' | 'dynamic') => rounded(worked({ ...functionCells, Z400: { formula, kind } }).value('Z400'))
describe('functions against answers from outside', () => {
  for (const table of [logicCases, lookupCases, textCases, informationCases, mathsCases, datesCases, statisticsCases, financeCases, everydayCases]) for (const [name, list] of Object.entries(table)) it(`N05 works out ${name} in a file as LibreOffice does`, () => {
    expect(list.map(([formula]) => [formula, result(formula, 'plain')])).toEqual(list.map(([formula, answer]) => [formula, rounded(answer)]))
  })
  for (const table of [publishedCases, datesPublishedCases, statisticsPublishedCases, financePublishedCases, financeDocumentedCases]) for (const [name, list] of Object.entries(table)) it(`N05 works out ${name} as Excel does`, () => {
    expect(list.map(([formula]) => [formula, result(formula, 'dynamic')])).toEqual(list.map(([formula, answer]) => [formula, rounded(answer)]))
  })
  for (const [name, list] of Object.entries(excelCases)) it(`N05 works out ${name} as Excel did in the workbook that a person saved`, () => {
    expect(list.map(([formula]) => [formula, result(formula, 'plain')])).toEqual(list.map(([formula, answer]) => [formula, rounded(answer)]))
  })
  it('N05 finds the true rate, or none, where XIRR of Excel gives almost 0 as the answer', () => {
    expect(['ROUND(XIRR({0,-100,110},{40000,40100,40465}),6)', 'XIRR({-100,90,-200},{40000,40100,40465})'].map((formula) => result(formula, 'dynamic'))).toEqual([0.1, '#NUM!'])
  })
})
