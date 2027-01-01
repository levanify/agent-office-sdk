import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { readFormula, storeFormula } from '../calculator/formula-text.ts'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { FormatRule } from '../model/sheet-parts.ts'
import { saysFormatRule } from './rule-words.ts'

const book = writtenWorkbook({ sheets: { Plan: { A1: 'North', A2: 'South', B1: 5 } } }),
  [sheet] = book.sheets
if (sheet === undefined) throw new Error('No sheet')
const at = { row: 1, column: 2 },
  formula = (text: string) => {
    const read = readFormula(text, { book, sheet, ...at })
    if (isRefusal(read)) throw new Error(read.message)
    return storeFormula(read)
  }
const area = book.areaOf(sheet, { fromRow: 1, toRow: 9, fromColumn: 2, toColumn: 2 })
if (area === undefined) throw new Error('No cells')
const rule = (more: Readonly<Record<string, unknown>>): FormatRule =>
  Schema.decodeUnknownSync(FormatRule)({
    id: 'e_1',
    areas: [area],
    priority: 1,
    stop: false,
    formulas: [],
    stops: [],
    ...more,
  })
it('S14 says in words when a cell changes its look', () => {
  const says = (more: Readonly<Record<string, unknown>>): string => saysFormatRule(book, sheet, rule(more), at)
  expect(says({ kind: 'cellIs', compare: 'between', formulas: [formula('=1'), formula('=$A$1')] })).toBe(
    'Values between 1 and $A$1',
  )
  expect(says({ kind: 'top10', rank: 5, percent: true, bottom: true })).toBe('The 5% smallest values')
  expect(says({ kind: 'expression', formulas: [formula('=B1>A1')] })).toBe('Where B1>A1 is true')
  expect(says({ kind: 'containsText', text: 'late' })).toBe('Text that has "late" in it')
})
