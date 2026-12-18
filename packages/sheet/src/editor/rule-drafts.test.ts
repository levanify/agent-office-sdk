import { describe, expect, it } from 'vitest'
import { calculated, contextOf, done, atNine, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import type { FormatRule, InputRule } from '../model/sheet-parts.ts'
import { draftOf, newDraft, ruleSaid, startStops } from './format-draft.ts'
import { inputDraftOf, inputRuleSaid, newInputDraft } from './input-draft.ts'
import type { RuleGround } from './rule-limits.ts'

const rich = calculated(), look = { fill: '#FFC7CE', colour: { theme: 'accent2', darker: 0.25 }, bold: true, border: { kind: 'thin', colour: '#FF0000' }, numberFormat: '0.0' } as const
const run = (file: OpenSheet, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): void => { done(file.request([edit], contextOf('u_1', 'k'), atNine)) }
function groundIn(file: OpenSheet): RuleGround { const { reader } = file, sheet = reader.sheetNamed('Deals'); if (sheet === undefined) throw new Error('No sheet'); return { book: reader, sheet, spot: { row: 2, column: 2 }, reading: { format: 'General', date1904: false, dayFirst: true, year: 2026 } } }
function formatOf(file: OpenSheet): FormatRule { const [first] = groundIn(file).sheet.parts.formatRules.toSorted((a, b) => a.priority - b.priority); if (first === undefined) throw new Error('No rule'); return first }
function inputOf(file: OpenSheet): InputRule { const found = groundIn(file).sheet.parts.inputRules.at(-1); if (found === undefined) throw new Error('No rule'); return found }
const formats = [
  { when: 'formula', formula: '=$B2>AVERAGE($B$2:$B$8)', look, stop: true }, { when: 'value', is: 'between', value: 1, and: '=$C$2', look }, { when: 'value', is: 'equal', value: 'North "A"', look }, { when: 'value', is: 'greaterThan', value: 0.125, look },
  { when: 'text', is: 'contains', text: 'a "b"', look }, { when: 'text', is: 'notContains', text: 'x', look }, { when: 'text', is: 'beginsWith', text: 'x', look }, { when: 'text', is: 'endsWith', text: 'x', look }, { when: 'highest', count: 3, look }, { when: 'lowest', count: 20, percent: true, look },
  { when: 'average', is: 'above', look }, { when: 'average', is: 'below', orEqual: true, look }, { when: 'average', is: 'above', deviations: 2, look }, { when: 'duplicates', look }, { when: 'unique', look }, { when: 'blanks', look }, { when: 'notBlanks', look }, { when: 'errors', look }, { when: 'noErrors', look }, { when: 'date', is: 'lastMonth', look },
  { when: 'colourScale', stops: [{ at: 'min', colour: '#F8696B' }, { at: { at: 'percentile', value: 40 }, colour: { theme: 'accent1' } }, { at: { formula: '=$B$2' }, colour: '#63BE7B' }] }, { when: 'bar', colour: '#638EC6', from: { at: 'num', value: -5 }, to: 'max', valueShown: false }, { when: 'icons', icons: '4Arrows', from: [{ at: 'percent', value: 0 }, { at: 'num', value: 3 }, { at: 'percentile', value: 50 }, { formula: '=$B$3' }], reversed: true },
] as const
const inputs = [
  { rule: { allow: 'list', from: ['Yes', 'No', 'May be'] }, help: { title: 'Answer', text: 'One of three' } }, { rule: { allow: 'list', from: 'Deals!C2:C5', dropdown: false }, blankAllowed: false }, { rule: { allow: 'wholeNumber', is: 'between', value: 1, and: 10 }, whenWrong: { do: 'warn', title: 'Odd', text: 'From 1 to 10' } },
  { rule: { allow: 'number', is: 'lessThan', value: '=$C$2*2' }, whenWrong: { do: 'nothing' } }, { rule: { allow: 'date', is: 'greaterThanOrEqual', value: { kind: 'date', date: '2026-12-31' } }, whenWrong: { do: 'mention' } }, { rule: { allow: 'time', is: 'lessThan', value: { kind: 'time', time: '09:30' } } }, { rule: { allow: 'textLength', is: 'lessThanOrEqual', value: 8 } }, { rule: { allow: 'formula', formula: '=COUNTIF($B$2:$B$8,B2)=1' } }, { rule: { allow: 'anything' }, help: { text: 'Any words' } },
] as const

describe('a rule in the form, and back', () => {
  it.each(formats)('S14 a rule of the kind $when is the same after it was opened and saved', (rule) => {
    const file = openSheet(rich), only = { sheet: 'Deals', rule: 1 }
    run(file, { edit: 'setConditionalFormats', range: 'Deals!B2:B8', rules: [rule] })
    const before = formatOf(file), draft = draftOf(groundIn(file), before), kept = ruleSaid(draft, groundIn(file).reading), touched = ruleSaid({ ...draft, lookTouched: true }, groundIn(file).reading)
    if ('wrong' in kept || 'wrong' in touched) throw new Error('The form does not take its own rule')
    expect(draft.lookWhole).toBe(true)
    run(file, { edit: 'setConditionalFormats', only, rules: [kept.ok] })
    expect(formatOf(file)).toEqual(before)
    if ('look' in rule) run(file, { edit: 'setConditionalFormats', only, rules: [touched.ok] })
    expect(formatOf(file)).toEqual(before)
  })
  it.each(inputs)('S25 a rule for typing of the kind $rule.allow is the same after it was opened and saved', (input) => {
    const file = openSheet(rich)
    run(file, { edit: 'setInputRule', range: 'Deals!B2:B8', ...input })
    const before = inputOf(file), said = inputRuleSaid(inputDraftOf(groundIn(file), before), groundIn(file).reading, new Set())
    if ('wrong' in said) throw new Error(said.wrong)
    run(file, { edit: 'setInputRule', only: { sheet: 'Deals', rule: groundIn(file).sheet.parts.inputRules.length }, ...said.ok })
    expect(inputOf(file)).toEqual(before)
  })
  it('S14 says what is missing in the form, in words', () => {
    const { reading } = groundIn(openSheet(rich)), wrong = (to: Partial<typeof newDraft>): unknown => { const said = ruleSaid({ ...newDraft, ...to }, reading); return 'wrong' in said ? said.wrong : said.ok }
    expect(wrong({})).toBe('Write a limit')
    expect(wrong({ when: 'highest', count: '2.5' })).toBe('Write how many cells, from 1 to 1000')
    expect(wrong({ when: 'bar', stops: [{ at: 'num', value: 'high', colour: '#638EC6' }, { at: 'max', value: '', colour: '#638EC6' }] })).toBe('"high" is not a number or a date. A formula begins with =')
    expect(wrong({ when: 'duplicates', look: {} })).toBe('Choose how the cells look when the rule holds')
    expect(wrong({ when: 'icons', icons: '3Flags', stops: startStops('icons', '3Flags') })).toMatchObject({ icons: '3Flags', from: [{ at: 'percent', value: 0 }, { at: 'percent', value: 33 }, { at: 'percent', value: 67 }] })
    expect(inputRuleSaid({ ...newInputDraft, choices: 'Yes, No\nMaybe' }, reading, new Set())).toMatchObject({ ok: { rule: { from: ['Yes', 'No', 'Maybe'] } } })
    expect(inputRuleSaid({ ...newInputDraft, choices: 'Regions' }, reading, new Set(['regions']))).toMatchObject({ ok: { rule: { from: 'Regions' } } })
    expect(inputRuleSaid({ ...newInputDraft, allow: 'date', value: 'soon', and: '1' }, reading, new Set())).toEqual({ wrong: '"soon" is not a number or a date. A formula begins with =' })
  })
})
