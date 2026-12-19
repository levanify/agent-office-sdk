import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import type { PasteHow } from './raw-edits.ts'
import { comingInTable, comingInText, landingOf, type Coming } from './pasting.ts'

const book = writtenWorkbook({ sheets: { Plan: { B2: 100, B3: '=B2*2', B4: 'North', C2: 7, C4: -3 } } }), [sheet] = book.sheets
if (sheet === undefined) throw new Error('No sheet')
const reading = { format: 'General', date1904: false, dayFirst: true, year: 2026 }, at = { fromRow: 2, toRow: 2, fromColumn: 2, toColumn: 2 }
const valuesOf = (coming: readonly (readonly Coming[])[], how: PasteHow, target = at): unknown => landingOf(book, sheet, target, coming, how)?.edits.find((e) => e.edit === 'setCells')?.['values']
const skip = { kind: 'skip' }, text = (words: string, how: PasteHow, target = at): unknown => valuesOf(comingInText(words, reading, how), how, target)

it('S23 works numbers from another program into the ones that are there', () => {
  expect(text('1000', { combine: 'multiply' })).toEqual([[100_000]])
  expect(text('2\t3\n2\t3\n2\t3', { combine: 'multiply' })).toEqual([[200, 21], ['=(B2*2)*2', 0], [skip, -9]])
  expect(text('-5', { combine: 'add' }, { ...at, toRow: 4 })).toEqual([[95], ['=(B2*2)+(-5)'], [skip]])
  expect(text('0', { combine: 'divide' })).toEqual([['=100/0']])
  expect(text('=1+1\twords', { combine: 'subtract' })).toEqual([['=100-(1+1)', skip]])
})
it('S23 leaves cells alone where the copy is empty, and empties them when it was not asked to skip', () => {
  expect(text('1\t\n\t4', { skipBlanks: true })).toEqual([[1, skip], [skip, 4]])
  expect(text('1\t\n\t4', {})).toEqual([[1, null], [null, 4]])
  expect(text('2\t\n', { skipBlanks: true, combine: 'multiply' })).toEqual([[200, skip]])
  expect(text('2\t\n', { combine: 'multiply' })).toEqual([[200, 0]])
  expect(text('1\t\n2\t3', { skipBlanks: true, swap: true, combine: 'add' })).toEqual([[101, 9], [skip, 3]])
})
it('S23 an empty cell that is skipped brings no look either', () => {
  const cell = (words: string) => ({ text: words, style: new Map([['font-weight', '700']]), rows: 1, columns: 1, kept: undefined }), how = { skipBlanks: true }
  expect(landingOf(book, sheet, at, comingInTable([[cell('1'), cell('')]], reading, how), how)?.edits.filter((e) => e.edit === 'setStyle').map((e) => e['range'])).toEqual(['Plan!B2'])
})
it('S19 knows which numbers of a copy were not up to date, and which were missing', () => {
  const cell = (words: string, value: number | undefined, state: 'out_of_date' | 'missing' | undefined) => ({ text: words, style: new Map<string, string>(), rows: 1, columns: 1, kept: { value, format: undefined, state } })
  const coming = comingInTable([[cell('1,235 (out of date)', 1234.56, 'out_of_date'), cell('7', 7, undefined), cell('#N/A', undefined, 'missing')]], reading, {}), made = landingOf(book, sheet, at, coming, {})
  expect([made?.old, made?.missing]).toEqual([['1,235 (out of date)'], 1])
  expect(valuesOf([coming[0]?.slice(0, 2) ?? []], {})).toEqual([[1234.56, 7]])
  expect(landingOf(book, sheet, at, coming, { what: 'formats' })).toMatchObject({ old: [], missing: 0 })
})
