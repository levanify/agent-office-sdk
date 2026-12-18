import { describe, expect, it } from 'vitest'
import { calculated, contextOf, done, atNine, openSheet, type OpenSheet } from '../../changing/on-the-rich-workbook.ts'
import { boxIn } from '../../model/boxes.ts'
import { writeBox } from '../../model/address.ts'

const rich = calculated(), whole = { allow: 'wholeNumber', is: 'greaterThan', value: 1 } as const
const run = (file: OpenSheet, input: Readonly<Record<string, unknown>>): void => { done(file.request([{ edit: 'setInputRule', ...input }], contextOf('u_1', `n${file.reader.sheetNamed('Deals')?.parts.inputRules.length ?? 0}x`), atNine)) }
const says = (file: OpenSheet): readonly string[] => { const sheet = file.reader.sheetNamed('Deals'); return (sheet?.parts.inputRules ?? []).map((r) => `${r.kind} ${r.areas.flatMap((a) => (sheet === undefined ? [] : boxIn(sheet, a) ?? [])).map((b) => writeBox(b)).join(' ')}`) }
function split(): OpenSheet {
  const file = openSheet(rich)
  run(file, { range: 'Deals!B2:B8', rule: whole })
  run(file, { range: 'Deals!B4:B5', rule: { allow: 'list', from: ['Yes', 'No'] } })
  return file
}

describe('one rule for typing among several', () => {
  it('S25 changes a rule in all its cells, also when they are in several blocks', () => {
    const file = split()
    expect(says(file)).toEqual(['whole B2:B3 B6:B8', 'list B4:B5'])
    run(file, { only: { sheet: 'Deals', rule: 1 }, rule: { ...whole, allow: 'number' } })
    expect(says(file)).toEqual(['decimal B2:B3 B6:B8', 'list B4:B5'])
  })
  it('S25 deletes a rule in all its cells, and leaves the others', () => {
    const file = split()
    run(file, { only: { sheet: 'Deals', rule: 1 }, rule: null })
    expect(says(file)).toEqual(['list B4:B5'])
  })
  it('S25 gives a rule other cells, and they have one rule each afterwards', () => {
    const file = split()
    run(file, { only: { sheet: 'Deals', rule: 2 }, range: 'Deals!B3:C6', rule: { allow: 'list', from: ['Yes'] } })
    expect(says(file)).toEqual(['whole B2 B7:B8', 'list B3:C6'])
  })
})
