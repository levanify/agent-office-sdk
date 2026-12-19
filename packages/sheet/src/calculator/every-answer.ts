import { formatNumber } from '@office/draw'
import { datesCases } from './dates-cases.data.ts'
import { datesPublishedCases } from './dates-published-cases.data.ts'
import { everydayCases } from './everyday-cases.data.ts'
import { excelCases } from './excel-cases.data.ts'
import { financeCases } from './finance-cases.data.ts'
import { financeDocumentedCases } from './finance-documented-cases.data.ts'
import { financePublishedCases } from './finance-published-cases.data.ts'
import { functionCells } from './function-cells.data.ts'
import { informationCases } from './information-cases.data.ts'
import { logicCases } from './logic-cases.data.ts'
import { lookupCases } from './lookup-cases.data.ts'
import { mathsCases } from './maths-cases.data.ts'
import { publishedCases } from './published-cases.data.ts'
import { statisticsCases } from './statistics-cases.data.ts'
import { statisticsPublishedCases } from './statistics-published-cases.data.ts'
import { textCases } from './text-cases.data.ts'
import { worked } from './worked-workbook.ts'

const formats = ['General', '#,##0.00_);(#,##0.00)', '0.00%', '0.0E+00', '# ?/?', 'd mmm yyyy h:mm', '[<1000]0;0.0,"k"'] as const
const exactly = (value: string | number | boolean | null): string => {
  if (typeof value !== 'number') return JSON.stringify(value)
  const bits = new DataView(new ArrayBuffer(8))
  bits.setFloat64(0, value)
  return `${bits.getUint32(0).toString(16).padStart(8, '0')}${bits.getUint32(4).toString(16).padStart(8, '0')}`
}
export function answers(): readonly string[] {
  const tables = [datesCases, datesPublishedCases, everydayCases, excelCases, financeCases, financeDocumentedCases, financePublishedCases, informationCases, logicCases, lookupCases, mathsCases, publishedCases, statisticsCases, statisticsPublishedCases, textCases]
  const formulas = [...new Set(tables.flatMap((table) => Object.values(table).flatMap((list) => list.map(([formula]) => formula))))], found: string[] = [], numbers = new Set<number>()
  for (const formula of formulas) {
    const value = worked({ ...functionCells, Z400: { formula, kind: 'dynamic' } }).value('Z400')
    if (typeof value === 'number') numbers.add(value)
    found.push(`${formula} ${exactly(value)}`)
  }
  for (const value of numbers) found.push(`${exactly(value)} ${formats.map((code) => formatNumber(value, code).text).join(' | ')}`)
  return found
}
