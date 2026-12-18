import { describe, expect, it } from 'vitest'
import { calculated, contextOf, done, atNine, openSheet, type OpenSheet } from '../../changing/on-the-rich-workbook.ts'
import { loadFormula, writeFormula } from '../../calculator/formula-text.ts'
import { boxIn } from '../../model/boxes.ts'
import { writeBox } from '../../model/address.ts'

const rich = calculated(), only = (rule: number) => ({ sheet: 'Deals', rule })
const run = (file: OpenSheet, input: Readonly<Record<string, unknown>>): void => { done(file.request([{ edit: 'setConditionalFormats', ...input }], contextOf(), atNine)) }
function says(file: OpenSheet): readonly string[] {
  const { reader: book } = file, sheet = book.sheetNamed('Deals')
  return (sheet?.parts.formatRules ?? []).toSorted((a, b) => a.priority - b.priority).map((r) => {
    const boxes = r.areas.flatMap((a) => (sheet === undefined ? [] : boxIn(sheet, a) ?? [])), [first] = boxes, formula = r.formulas[0]
    return [r.kind, boxes.map((b) => writeBox(b)).join(' '), formula === undefined || sheet === undefined || first === undefined ? '' : writeFormula(loadFormula(formula), { book, sheet, row: first.fromRow, column: first.fromColumn })].join(' ').trim()
  })
}
function three(): OpenSheet {
  const file = openSheet(rich), look = { fill: '#FFC7CE' }
  run(file, { range: 'Deals!B2:D4', rules: [{ when: 'formula', formula: '$B2>4', look }, { when: 'duplicates', look }, { when: 'bar', colour: { theme: 'accent1' } }] })
  return file
}

describe('one conditional format among several', () => {
  it('S14 changes one rule, and leaves its place in the order, its cells and the others', () => {
    const file = three()
    run(file, { only: only(2), rules: [{ when: 'value', is: 'greaterThan', value: 5, look: { bold: true } }] })
    expect(says(file)).toEqual(['expression B2:D4 $B2>4', 'cellIs B2:D4 5', 'dataBar B2:D4'])
  })
  it('S14 deletes one rule', () => {
    const file = three()
    run(file, { only: only(1), rules: null })
    expect(says(file)).toEqual(['duplicateValues B2:D4', 'dataBar B2:D4'])
  })
  it('S14 moves one rule up, and first is applied first', () => {
    const file = three()
    run(file, { only: only(3), place: 1 })
    expect(says(file)).toEqual(['dataBar B2:D4', 'expression B2:D4 $B2>4', 'duplicateValues B2:D4'])
    run(file, { only: only(1), place: 9 })
    expect(says(file)).toEqual(['expression B2:D4 $B2>4', 'duplicateValues B2:D4', 'dataBar B2:D4'])
  })
  it('S14 gives one rule other cells, and its relative places go with it', () => {
    const file = three()
    run(file, { only: only(1), range: 'Deals!C3:C9' })
    expect(says(file)[0]).toBe('expression C3:C9 $B3>4')
  })
  it('S14 says what is wrong when there is no such rule, or two rules for one', () => {
    const file = three(), tried = (input: Readonly<Record<string, unknown>>): string => { const made = file.request([{ edit: 'setConditionalFormats', ...input }], contextOf(), atNine); return 'refusal' in made ? made.refusal.message : 'done' }
    expect(tried({ only: only(4), rules: null })).toBe('Deals has 3 rules, so there is no rule 4')
    expect(tried({ only: only(1), rules: [{ when: 'blanks', look: { bold: true } }, { when: 'blanks', look: { bold: true } }] })).toBe('One rule can only become one rule')
    expect(tried({ rules: null })).toBe('Give "range" and "rules", or "only" with the number of one rule')
    expect(tried({ only: only(1), range: 'Revenue!B2' })).toBe('A rule stays on its sheet. Make a new one on the other sheet')
  })
})
