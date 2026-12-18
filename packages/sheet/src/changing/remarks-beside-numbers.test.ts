import { refuse } from '@office/core'
import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { valueAt } from '../read/values-at.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'

const inputs = calculated(writtenWorkbook({ sheets: { Inputs: {
  A1: 'Assumptions', A2: 'SEK million unless stated', A4: 'Item', B4: 'Unit', C4: 'Base', D4: 'Source',
  A5: 'Growth', B5: '%', C5: 0.07, D5: 'Our view: fades from 7.5% in 2025', A6: 'Cost of capital', B6: '%', C6: 0.089, D6: 'Brief: 8.9%', A7: 'Net debt', B7: 'SEK million', C7: 142, D7: 'Annual report',
} } }))
const edits = {
  remark: [{ edit: 'setCells', at: 'Inputs!D5', values: [['2026 cut from 7.0% to 6.0%']] }, { edit: 'setCells', at: 'Inputs!D6', values: [['Was EUR 5 million, now a share of 9.4%']] }],
  neighbour: [{ edit: 'setCells', at: 'Inputs!C5', values: [[0.06]] }],
  unitOfTable: [{ edit: 'setCells', at: 'Inputs!A2', values: [['SEK thousand unless stated']] }],
  unitOfLine: [{ edit: 'setCells', at: 'Inputs!B7', values: [['EUR million']] }],
  source: [{ edit: 'citeSource', at: 'Inputs!C7', note: 'From the annual report' }],
} as const
const marksOf = (some: readonly { readonly edit: string }[]): readonly (string | undefined)[] => {
  const file = openSheet(inputs), marks = [valueAt(file.reader, 'Inputs!C7')?.mark]
  done(file.request(some, contextOf(), atNine))
  return [...marks, valueAt(file.reader, 'Inputs!C7')?.mark]
}
const asks = (one: readonly { readonly edit: string }[], other: readonly { readonly edit: string }[]): boolean => {
  const file = openSheet(inputs), before = done(file.request(one, contextOf('u_1', 'a'), atNine)), mine = done(openSheet(inputs).request(other, contextOf('u_2', 'b'), atNine))
  return 'refusal' in file.accept(mine.edits, atNine, { allow: (touches) => (file.clashes(touches, before.touched) ? refuse('changed_since', 'Somebody else has changed this') : undefined) })
}

describe('a remark beside a number, and the unit of a table', () => {
  it.each(['remark', 'neighbour'] as const)('L03 leaves a number as it was when the %s of another line changes', (which) => { const [before, after] = marksOf(edits[which]); expect(after).toBe(before) })
  it.each(['unitOfTable', 'unitOfLine', 'source'] as const)('L03 notices the %s of a number', (which) => { const [before, after] = marksOf(edits[which]); expect(after).not.toBe(before) })
  it('E19 asks nobody about a remark with a percent sign in it, and does ask about the unit of the table', () => {
    const typed = [{ edit: 'setCells', at: 'Inputs!C7', values: [[150]] }]
    expect([asks(edits.remark, typed), asks(edits.unitOfTable, typed), asks(edits.unitOfLine, typed)]).toEqual([false, true, true])
  })
})
