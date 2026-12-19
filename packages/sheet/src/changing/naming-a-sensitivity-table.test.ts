import { describe, expect, it } from 'vitest'
import { atNine, contextOf, formulasIn, shown } from './on-the-rich-workbook.ts'
import { doing, made, type Asked } from './trying-edits.ts'

const twoInputs = () => {
  const file = made({ S: { A1: 10, A2: 2, A3: '=A1*A2', D1: '=A3', E1: 1, F1: 2, D2: 5, D3: 6 } })
  doing(file, { edit: 'setSensitivityTable', range: 'S!D1:F3', rowInput: 'S!A2', columnInput: 'S!A1' })
  return file
}
const naming = (at: string, more: object = { remove: true }): Asked => ({ edit: 'setSensitivityTable', table: `S!${at}`, ...more })
const answer = (file: ReturnType<typeof twoInputs>, asked: Asked): string => { const told = file.request([asked], contextOf(), atNine); return 'refusal' in told ? `${told.refusal.refused}: ${told.refusal.message}` : 'done' }

describe('naming a sensitivity table', () => {
  it.each(['D1', 'E1', 'F1', 'D2', 'D3', 'E2', 'F3'])('S15 takes any cell in it: %s', (at) => {
    const file = twoInputs()
    expect(shown(file, 'S!E2 S!F3')).toEqual([5, 12])
    expect(answer(file, naming(at))).toBe('done')
    expect(shown(file, 'S!E2 S!F3 S!D1 S!E1')).toEqual([null, null, 20, 1])
  })
  it('S15 makes it larger from the cell in its corner, and makes no second table', () => {
    const file = twoInputs()
    doing(file, { edit: 'setCells', at: 'S!D4', values: [[7]] })
    doing(file, naming('D1', { range: 'S!D1:F4' }))
    expect(shown(file, 'S!E4 S!F4 S!F3')).toEqual([7, 14, 12])
  })
  it('S15 refuses a cell beside it, and the input it uses', () => {
    const file = twoInputs()
    expect([answer(file, naming('G2')), answer(file, naming('D4')), answer(file, naming('A1'))].map((a) => a.slice(0, 12))).toEqual(['invalid: S!G', 'invalid: S!D', 'invalid: S!A'])
  })
  it('S15 asks which one, when a cell is the edge of two tables', () => {
    const file = made({ S: { A1: 10, A2: 2, E4: '=A1', D5: 3, E3: 7, F3: 1 } })
    doing(file, { edit: 'setSensitivityTable', range: 'S!D4:E5', columnInput: 'S!A1' })
    doing(file, { edit: 'setSensitivityTable', range: 'S!E3:F4', rowInput: 'S!A1' })
    expect(answer(file, naming('E4'))).toContain('S!E5')
    expect(answer(file, naming('E5'))).toBe('done')
  })
})
