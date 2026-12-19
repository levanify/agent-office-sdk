import { describe, expect, it } from 'vitest'
import { kindsBesideCells } from '../model/beside-cells.ts'
import { datesCases } from './dates-cases.data.ts'
import { financeCases } from './finance-cases.data.ts'
import { functionCells } from './function-cells.data.ts'
import { informationCases } from './information-cases.data.ts'
import { logicCases } from './logic-cases.data.ts'
import { lookupCases } from './lookup-cases.data.ts'
import { mathsCases } from './maths-cases.data.ts'
import { publishedCases } from './published-cases.data.ts'
import { statisticsCases } from './statistics-cases.data.ts'
import { textCases } from './text-cases.data.ts'
import { worked } from './worked-workbook.ts'

const tables = [logicCases, lookupCases, textCases, informationCases, mathsCases, datesCases, statisticsCases, financeCases, publishedCases]
const more = ['CELL("address",A1)', 'CELL("width",A1)', 'CELL("format",A1)', 'CELL("color",A1)', 'CELL("protect",A1)', 'CELL("filename",A1)', 'CELL("prefix",A1)', 'CELL("parentheses",A1)', 'CELL("type",A1)', 'CELL("row",A1)', 'CELL("col",A1)', 'CELL("contents",A1)', 'RANDARRAY(2,2)', 'RAND()', 'RANDBETWEEN(1,9)', 'NOW()', 'TODAY()', 'DATEVALUE("1 May")', 'TIMEVALUE("1 May 12:00")', 'VALUE("1 May")', '"1 May"+1', '-"1 May"', 'SUM("1 May",1)', 'DAY("1 May")', 'TEXT("1 May","d")', 'VALUETOTEXT("1 May")', 'NUMBERVALUE("1 May")', 'SUBTOTAL(109,A1:A5)', 'SUBTOTAL(9,A1:A5)', 'AGGREGATE(9,5,A1:A5)', 'AGGREGATE(14,5,A1:A5,1)', 'ADDRESS(1,1,1,TRUE,"S")', 'SHEET()', 'SHEETS()', 'FORMULATEXT(A1)', 'COLUMNS(A1:B3)', 'INDIRECT("S!A1")', 'OFFSET(A1,1,1)', 'ROW()', 'COLUMN()', 'ROW(A1:A3)', 'INFO("osversion")', 'COUNTIF(A1:A5,"1 May")', 'SUMIF(A1:A5,">1 May")', 'MATCH("1 May",A1:A5,0)', 'IF("1 May">1,1,2)', 'SUM(F2:INDEX(A1:A5,2))']
describe('what results rest on beside the cells', () => {
  it.each(tables.map((t, i) => [i, [...Object.values(t).flat().map(([formula]) => formula), ...(i === 0 ? more : [])]] as const))('N05 every function says beforehand what it asks beside the cells (list %i)', (_, formulas) => {
    const cells = Object.fromEntries(formulas.map((formula, i) => [`Z${400 + i * 40}`, { formula, kind: 'dynamic' as const }])), { calculator, book } = worked({ ...functionCells, ...cells }), { desk, standing } = calculator.workings
    const missed = kindsBesideCells.flatMap((kind) => [...desk.asking(kind)].filter((node) => !standing.declared(node).includes(kind) && !(kind === 'merges' && node.kind === 'spilling')).map((node) => `${kind}: ${formulas[((book.sheets[0]?.rows.positionOf(node.at.rowKey) ?? 0) - 400) / 40] ?? ''}`))
    expect(missed).toEqual([])
  })
})
