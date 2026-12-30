import { describe, expect, it } from 'vitest'
import { writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, undone, type Asked } from './trying-edits.ts'

const rule = { when: 'value', is: 'lessThan', value: 5, look: { fill: '#FFC7CE' } }
const deals = (range: string): OpenSheet =>
  doing(
    made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4 }, Other: { A1: 1, B1: 2 } }),
    { edit: 'setTable', name: 'Deals', range: 'S!A1:C3' },
    { edit: 'setConditionalFormats', range, rules: [rule] },
  )
const areasOf = (file: OpenSheet): readonly string[] =>
  file.reader.sheets.flatMap((sheet) =>
    sheet.parts.formatRules.map((one) =>
      one.areas
        .flatMap((area) => boxIn(sheet, area) ?? [])
        .map((box) => writeBox(box))
        .join(' '),
    ),
  )
const paste = (what: string): Asked => ({ edit: 'copyCells', from: 'Other!A1:B1', to: 'S!A4', what })

describe('a conditional format of a table with cells pasted under it', () => {
  it('S14 S07 stays off the pasted cells when it reached further than the table, also when the table takes them in', () => {
    expect(areasOf(doing(deals('S!A2:C5'), paste('everything')))).toEqual(['A2:C3 C4 A5:C5'])
    expect(undone(deals('S!A2:C5'), paste('everything'))).toBe(true)
  })
  it('S14 S07 goes on with the table when it ended where the table ended', () => {
    expect(areasOf(doing(deals('S!A2:C3'), paste('everything')))).toEqual(['A2:C4'])
    expect(areasOf(doing(deals('S!A2:C3'), paste('values')))).toEqual(['A2:C4'])
  })
})
