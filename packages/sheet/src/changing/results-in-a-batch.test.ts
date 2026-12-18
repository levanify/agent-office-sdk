import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, type Asked } from './trying-edits.ts'

const type = (at: string, ...row: readonly (string | number)[]): Asked => ({ edit: 'setCells', at: `S!${at}`, values: [row] })
const together = (file: OpenSheet, ...edits: readonly Asked[]): OpenSheet => { done(file.request(edits, contextOf(), atNine)); return file }

describe('results between the edits of one request', () => {
  it('S15 S19 fills with what a sensitivity table gives after the edits before it', () => {
    const file = made({ S: { A1: 10, A2: 2, D1: '=A1*A2', C2: 5, C3: 6 } })
    doing(file, { edit: 'setSensitivityTable', range: 'S!C1:D3', columnInput: 'S!A1' })
    together(file, type('A2', 3), { edit: 'fillCells', range: 'S!D2:E2', direction: 'right' })
    expect(shown(file, 'S!D2 S!E2')).toEqual([15, 15])
  })
  it('S09 sees a block that has grown in the same request when it merges', () => {
    const file = made({ S: { A1: 1, B1: '=SEQUENCE(A1)', C1: '=SUM(B1:B3)' } })
    expect(file.request([type('A1', 3), { edit: 'mergeCells', range: 'S!B2:C2', how: 'merge' }], contextOf(), atNine)).toMatchObject({ index: 1, refusal: {} })
    doing(file, type('A1', 3))
    expect(shown(file, 'S!C1')).toEqual([6])
  })
  it('S09 sees that a block has shrunk in the same request when it merges', () => {
    const file = together(made({ S: { A1: 3, B1: '=SEQUENCE(A1)' } }), type('A1', 1), { edit: 'mergeCells', range: 'S!B2:C2', how: 'merge' })
    expect(file.reader.sheets[0]?.parts.merges).toHaveLength(1)
  })
})
