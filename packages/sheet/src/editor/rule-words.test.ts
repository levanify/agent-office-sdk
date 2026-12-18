import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { readFormula, storeFormula } from '../calculator/formula-text.ts'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { FormatRule, InputRule } from '../model/sheet-parts.ts'
import { choicesOf, judgeTyped, saysLimit } from './input-rules.ts'
import { saysFormatRule } from './rule-words.ts'

const book = writtenWorkbook({ sheets: { Plan: { A1: 'North', A2: 'South', B1: 5 } } }), [sheet] = book.sheets
if (sheet === undefined) throw new Error('No sheet')
const at = { row: 1, column: 2 }, formula = (text: string) => { const read = readFormula(text, { book, sheet, ...at }); if (isRefusal(read)) throw new Error(read.message); return storeFormula(read) }
const area = book.areaOf(sheet, { fromRow: 1, toRow: 9, fromColumn: 2, toColumn: 2 })
if (area === undefined) throw new Error('No cells')
const rule = (more: Readonly<Record<string, unknown>>): FormatRule => FormatRule.parse({ id: 'e_1', areas: [area], priority: 1, stop: false, formulas: [], stops: [], ...more })
const limit = (more: Readonly<Record<string, unknown>>): InputRule => InputRule.parse({ id: 'e_2', areas: [area], kind: 'whole', compare: 'between', blankAllowed: true, dropdown: true, strict: 'stop', ...more })
it('S11 says in words when a cell changes its look', () => {
  const says = (more: Readonly<Record<string, unknown>>): string => saysFormatRule(book, sheet, rule(more), at)
  expect(says({ kind: 'cellIs', compare: 'between', formulas: [formula('=1'), formula('=$A$1')] })).toBe('Values between 1 and $A$1')
  expect(says({ kind: 'top10', rank: 5, percent: true, bottom: true })).toBe('The 5% smallest values')
  expect(says({ kind: 'expression', formulas: [formula('=B1>A1')] })).toBe('Where B1>A1 is true')
  expect(says({ kind: 'containsText', text: 'late' })).toBe('Text that has "late" in it')
})
it('S10 says what may be typed in a cell, and refuses the rest', () => {
  const list = limit({ kind: 'list', first: formula('=$A$1:$A$2') }), whole = limit({ first: formula('=1'), second: formula('=10') }), judged = (one: InputRule, value: number | string): string | undefined => { book.putPart(sheet.id, 'inputRules', [one]); return judgeTyped(book, sheet, at, value)?.message }
  expect(choicesOf(book, sheet, list)).toEqual(['North', 'South'])
  expect(saysLimit(book, sheet, whole, at)).toBe('a whole number between 1 and 10')
  expect([judged(whole, 7), judged(whole, 7.5), judged(whole, 11)]).toEqual([undefined, 'This cell takes a whole number between 1 and 10', 'This cell takes a whole number between 1 and 10'])
  expect([judged(list, 'South'), judged(list, 'East')]).toEqual([undefined, 'This cell takes one of the choices in the list'])
})
