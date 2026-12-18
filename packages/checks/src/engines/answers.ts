import { formatNumber } from '@office/draw'
import { datesCases } from '../../../sheet/src/calculator/dates-cases.data.ts'
import { datesPublishedCases } from '../../../sheet/src/calculator/dates-published-cases.data.ts'
import { financeCases } from '../../../sheet/src/calculator/finance-cases.data.ts'
import { financeDocumentedCases } from '../../../sheet/src/calculator/finance-documented-cases.data.ts'
import { financePublishedCases } from '../../../sheet/src/calculator/finance-published-cases.data.ts'
import { functionCells } from '../../../sheet/src/calculator/function-cells.data.ts'
import { informationCases } from '../../../sheet/src/calculator/information-cases.data.ts'
import { logicCases } from '../../../sheet/src/calculator/logic-cases.data.ts'
import { lookupCases } from '../../../sheet/src/calculator/lookup-cases.data.ts'
import { mathsCases } from '../../../sheet/src/calculator/maths-cases.data.ts'
import { publishedCases } from '../../../sheet/src/calculator/published-cases.data.ts'
import { statisticsCases } from '../../../sheet/src/calculator/statistics-cases.data.ts'
import { statisticsPublishedCases } from '../../../sheet/src/calculator/statistics-published-cases.data.ts'
import { textCases } from '../../../sheet/src/calculator/text-cases.data.ts'
import { worked } from '../../../sheet/src/calculator/worked-workbook.ts'

const formats = ['General', '#,##0.00_);(#,##0.00)', '0.00%', '0.0E+00', '# ?/?', 'd mmm yyyy h:mm', '[<1000]0;0.0,"k"'] as const
const exactly = (value: string | number | boolean | null): string => {
  if (typeof value !== 'number') return JSON.stringify(value)
  const bits = new DataView(new ArrayBuffer(8))
  bits.setFloat64(0, value)
  return `${bits.getUint32(0).toString(16).padStart(8, '0')}${bits.getUint32(4).toString(16).padStart(8, '0')}`
}
export function answers(): readonly string[] {
  const tables = [datesCases, datesPublishedCases, financeCases, financeDocumentedCases, financePublishedCases, informationCases, logicCases, lookupCases, mathsCases, publishedCases, statisticsCases, statisticsPublishedCases, textCases]
  const formulas = [...new Set(tables.flatMap((table) => Object.values(table).flatMap((list) => list.map(([formula]) => formula))))], found: string[] = [], numbers = new Set<number>()
  for (const formula of formulas) {
    const value = worked({ ...functionCells, Z400: { formula, kind: 'dynamic' } }).value('Z400')
    if (typeof value === 'number') numbers.add(value)
    found.push(`${formula} ${exactly(value)}`)
  }
  for (const value of numbers) found.push(`${exactly(value)} ${formats.map((code) => formatNumber(value, code).text).join(' | ')}`)
  return found
}
